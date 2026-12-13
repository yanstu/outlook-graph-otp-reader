import json
import unittest
from datetime import datetime, timezone
from typing import Dict, List, Optional, Tuple

from outlook_otp import (
    AccountCredential,
    GraphAPIError,
    MicrosoftGraphClient,
    extract_otp,
    strip_html,
)


class FakeTransport:
    def __init__(self, responses: List[Tuple[int, str]]) -> None:
        self.responses = list(responses)
        self.calls: List[Tuple[str, str]] = []

    def __call__(
        self,
        method: str,
        url: str,
        headers: Dict[str, str],
        body: Optional[bytes],
        timeout: float,
    ) -> Tuple[int, str]:
        self.calls.append((method, url))
        if not self.responses:
            raise AssertionError(f"Unexpected call: {method} {url}")
        return self.responses.pop(0)


class OutlookOtpTests(unittest.TestCase):
    def test_parse_four_part_credential(self) -> None:
        cred = AccountCredential.parse("user@hotmail.com----Pass123----cid-999----rt-abc")
        self.assertEqual(cred.email, "user@hotmail.com")
        self.assertEqual(cred.password, "Pass123")
        self.assertEqual(cred.client_id, "cid-999")
        self.assertEqual(cred.refresh_token, "rt-abc")

    def test_parse_three_part_credential(self) -> None:
        cred = AccountCredential.parse("user@outlook.com----cid-1----rt-2")
        self.assertEqual(cred.password, "")
        self.assertEqual(cred.client_id, "cid-1")

    def test_strip_html_removes_styles_and_decodes_entities(self) -> None:
        raw = "<html><style>.box{color:#123456}</style><body><p>Code:&nbsp;<b>482910</b></p></body></html>"
        self.assertEqual(strip_html(raw), "Code: 482910")

    def test_extract_otp_context_and_year_filtering(self) -> None:
        body = "Copyright 2026 Example Corp. Your verification code is 739104. Valid for 10 min."
        self.assertEqual(extract_otp(body), "739104")

        zh_body = "【示例服务】您的登录验证码：581920，请在 5 分钟内完成验证。"
        self.assertEqual(extract_otp(zh_body), "581920")

        self.assertEqual(extract_otp("Color #654321 and OTP 908172"), "908172")

    def test_junkemail_fallback_and_token_caching(self) -> None:
        token_resp = json.dumps({"access_token": "tok_live_1", "expires_in": 3600})
        inbox_resp = json.dumps({"value": []})
        junk_resp = json.dumps(
            {
                "value": [
                    {
                        "id": "m-2",
                        "subject": "Your login verification code",
                        "from": {"emailAddress": {"address": "noreply@service.example"}},
                        "receivedDateTime": "2026-12-13T07:30:00Z",
                        "bodyPreview": "Your verification code is 614829",
                        "body": {
                            "contentType": "html",
                            "content": "<div>Your verification code is <strong>614829</strong></div>",
                        },
                    }
                ]
            }
        )
        transport = FakeTransport([(200, token_resp), (200, inbox_resp), (200, junk_resp)])
        cred = AccountCredential("demo@hotmail.com", "cid", "rt")
        client = MicrosoftGraphClient(cred, transport=transport)

        hit = client.find_latest_otp(
            sender_contains="service.example",
            since=datetime(2026, 12, 13, 7, 0, tzinfo=timezone.utc),
        )
        self.assertIsNotNone(hit)
        assert hit is not None
        code, msg = hit
        self.assertEqual(code, "614829")
        self.assertEqual(msg.folder, "junkemail")
        # Token fetched once and reused for both inbox and junkemail requests.
        token_calls = [u for _, u in transport.calls if "oauth2/v2.0/token" in u]
        self.assertEqual(len(token_calls), 1)

    def test_oauth_error_raises_graph_api_error(self) -> None:
        transport = FakeTransport([(400, '{"error":"invalid_grant"}')])
        client = MicrosoftGraphClient(AccountCredential("demo@hotmail.com", "cid", "bad"), transport=transport)
        with self.assertRaises(GraphAPIError) as ctx:
            client.get_access_token()
        self.assertEqual(ctx.exception.status, 400)


if __name__ == "__main__":
    unittest.main()
