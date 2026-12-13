#!/usr/bin/env python3
"""
outlook_otp - Zero-dependency Python CLI & library for reading Outlook / Hotmail
verification codes (OTP) via Microsoft OAuth2 Refresh Token + Microsoft Graph API.

Supports:
- Standard `email----password----client_id----refresh_token` account strings
- Automatic access_token exchange & in-memory expiry caching
- Inbox + Junk Email (`junkemail`) automatic fallback
- Clean HTML stripping and context-aware OTP extraction (4-8 digits)
- Polling (`wait_for_otp`) with sender/subject/time filtering
- Optional HTTP/HTTPS proxy via standard environment variables or explicit opener
"""

from __future__ import annotations

import argparse
import dataclasses
import html
import json
import re
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
from datetime import datetime, timezone
from typing import Any, Callable, Dict, Iterable, List, Optional, Sequence, Tuple

TOKEN_URL_COMMON = "https://login.microsoftonline.com/common/oauth2/v2.0/token"
TOKEN_URL_CONSUMERS = "https://login.microsoftonline.com/consumers/oauth2/v2.0/token"
GRAPH_BASE = "https://graph.microsoft.com/v1.0"
DEFAULT_SCOPE = "https://graph.microsoft.com/Mail.Read offline_access"

# Patterns ordered from highest-confidence context-anchored matches to generic digits.
_CONTEXT_OTP_PATTERNS: Tuple[re.Pattern[str], ...] = (
    re.compile(
        r"(?:verification\s*code|security\s*code|one[-\s]?time\s*(?:passcode|code|password)|"
        r"passcode|pin\s*code|otp|confirm(?:ation)?\s*code|login\s*code|auth(?:entication)?\s*code|"
        r"验证码|校验码|动态码|安全代码|登录码|确认码)"
        r"[^0-9A-Za-z]{0,24}([0-9]{4,8})\b",
        re.IGNORECASE,
    ),
    re.compile(
        r"\b([0-9]{4,8})\s*(?:is\s+your\s+(?:verification|security|login|confirmation|one[-\s]?time)\s+code|"
        r"为您的验证码|是您的验证码)",
        re.IGNORECASE,
    ),
)

_FALLBACK_DIGIT_PATTERN = re.compile(r"(?<!\d)([0-9]{6}|[0-9]{4}|[0-9]{5}|[0-9]{8})(?!\d)")
_STYLE_SCRIPT_RE = re.compile(r"<(script|style)[^>]*>.*?</\1>", re.IGNORECASE | re.DOTALL)
_HTML_TAG_RE = re.compile(r"<[^>]+>")
_WHITESPACE_RE = re.compile(r"\s+")
_YEAR_LIKE = {str(y) for y in range(1990, 2036)}


class GraphAPIError(RuntimeError):
    """Raised when Microsoft OAuth2 or Graph API returns an HTTP error."""

    def __init__(self, status: int, message: str, body: str = "") -> None:
        super().__init__(f"HTTP {status}: {message}")
        self.status = status
        self.body = body


@dataclasses.dataclass(frozen=True)
class AccountCredential:
    email: str
    client_id: str
    refresh_token: str
    password: str = ""
    tenant: str = "consumers"

    @classmethod
    def parse(cls, line: str, delimiter: str = "----", tenant: str = "consumers") -> "AccountCredential":
        """
        Parse common credential line formats:
        - email----password----client_id----refresh_token
        - email----client_id----refresh_token
        - email|password|client_id|refresh_token (when delimiter='|')
        """
        raw = line.strip()
        if not raw or raw.startswith("#"):
            raise ValueError("Empty or comment credential line")
        parts = [p.strip() for p in raw.split(delimiter)]
        if len(parts) >= 4:
            email, password, client_id, refresh_token = parts[0], parts[1], parts[2], parts[3]
        elif len(parts) == 3:
            email, client_id, refresh_token = parts[0], parts[1], parts[2]
            password = ""
        else:
            raise ValueError(
                f"Expected 3 or 4 fields separated by {delimiter!r}, got {len(parts)}"
            )
        if "@" not in email or not client_id or not refresh_token:
            raise ValueError("Credential is missing email, client_id, or refresh_token")
        return cls(
            email=email,
            password=password,
            client_id=client_id,
            refresh_token=refresh_token,
            tenant=tenant,
        )


@dataclasses.dataclass(frozen=True)
class MailMessage:
    message_id: str
    folder: str
    subject: str
    sender: str
    received_at: Optional[datetime]
    body_text: str
    body_preview: str


def strip_html(raw: str) -> str:
    """Convert HTML mail body into normalized plain text suitable for OTP regex matching."""
    if not raw:
        return ""
    cleaned = _STYLE_SCRIPT_RE.sub(" ", raw)
    cleaned = _HTML_TAG_RE.sub(" ", cleaned)
    cleaned = html.unescape(cleaned)
    return _WHITESPACE_RE.sub(" ", cleaned).strip()


def parse_iso_datetime(value: Optional[str]) -> Optional[datetime]:
    if not value:
        return None
    normalized = value.strip()
    if normalized.endswith("Z"):
        normalized = normalized[:-1] + "+00:00"
    try:
        dt = datetime.fromisoformat(normalized)
        return dt if dt.tzinfo else dt.replace(tzinfo=timezone.utc)
    except ValueError:
        return None


def extract_otp(
    text: str,
    *,
    subject: str = "",
    custom_pattern: Optional[str] = None,
    lengths: Sequence[int] = (6, 4, 5, 8),
) -> Optional[str]:
    """
    Extract a verification code from subject + body text.
    Prefers keyword-anchored matches before falling back to standalone digit tokens.
    """
    combined = f"{subject}\n{text}".strip()
    if not combined:
        return None

    if custom_pattern:
        m = re.search(custom_pattern, combined, re.IGNORECASE)
        if m:
            return m.group(1) if m.lastindex else m.group(0)
        return None

    allowed_lengths = set(lengths)

    for pattern in _CONTEXT_OTP_PATTERNS:
        for match in pattern.finditer(combined):
            code = match.group(1)
            if len(code) in allowed_lengths and code not in _YEAR_LIKE:
                return code

    for match in _FALLBACK_DIGIT_PATTERN.finditer(combined):
        code = match.group(1)
        if len(code) in allowed_lengths and code not in _YEAR_LIKE:
            # Skip obvious color codes or port/date fragments immediately preceded by '#'
            start = match.start(1)
            if start > 0 and combined[start - 1] == "#":
                continue
            return code

    return None


TransportFn = Callable[[str, str, Dict[str, str], Optional[bytes], float], Tuple[int, str]]


def _default_transport(
    method: str,
    url: str,
    headers: Dict[str, str],
    body: Optional[bytes],
    timeout: float,
) -> Tuple[int, str]:
    req = urllib.request.Request(url, data=body, headers=headers, method=method)
    try:
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            return resp.status, resp.read().decode("utf-8", errors="replace")
    except urllib.error.HTTPError as exc:
        err_body = exc.read().decode("utf-8", errors="replace") if exc.fp else ""
        return exc.code, err_body


class MicrosoftGraphClient:
    """Lightweight Microsoft Graph mail reader backed by an OAuth2 refresh_token."""

    def __init__(
        self,
        credential: AccountCredential,
        *,
        scope: str = DEFAULT_SCOPE,
        timeout: float = 20.0,
        transport: Optional[TransportFn] = None,
    ) -> None:
        self.credential = credential
        self.scope = scope
        self.timeout = timeout
        self._transport = transport or _default_transport
        self._access_token: Optional[str] = None
        self._token_expires_at: float = 0.0

    @property
    def token_endpoint(self) -> str:
        if self.credential.tenant == "common":
            return TOKEN_URL_COMMON
        if self.credential.tenant == "consumers":
            return TOKEN_URL_CONSUMERS
        return f"https://login.microsoftonline.com/{self.credential.tenant}/oauth2/v2.0/token"

    def get_access_token(self, force_refresh: bool = False) -> str:
        now = time.monotonic()
        if not force_refresh and self._access_token and now < self._token_expires_at - 60:
            return self._access_token

        form_data = urllib.parse.urlencode(
            {
                "client_id": self.credential.client_id,
                "grant_type": "refresh_token",
                "refresh_token": self.credential.refresh_token,
                "scope": self.scope,
            }
        ).encode("utf-8")

        status, body = self._transport(
            "POST",
            self.token_endpoint,
            {"Content-Type": "application/x-www-form-urlencoded", "Accept": "application/json"},
            form_data,
            self.timeout,
        )
        if status != 200:
            raise GraphAPIError(status, "OAuth2 token refresh failed", body)

        payload = json.loads(body)
        token = payload.get("access_token")
        if not token:
            raise GraphAPIError(500, "OAuth2 response missing access_token", body)

        expires_in = int(payload.get("expires_in", 3600))
        self._access_token = str(token)
        self._token_expires_at = now + max(expires_in, 120)
        return self._access_token

    def list_messages(self, folder: str = "inbox", top: int = 10) -> List[MailMessage]:
        token = self.get_access_token()
        query = urllib.parse.urlencode(
            {
                "$top": str(max(1, min(top, 50))),
                "$orderby": "receivedDateTime desc",
                "$select": "id,subject,from,receivedDateTime,bodyPreview,body",
            }
        )
        url = f"{GRAPH_BASE}/me/mailFolders/{urllib.parse.quote(folder)}/messages?{query}"
        status, body = self._transport(
            "GET",
            url,
            {"Authorization": f"Bearer {token}", "Accept": "application/json"},
            None,
            self.timeout,
        )
        if status == 401:
            token = self.get_access_token(force_refresh=True)
            status, body = self._transport(
                "GET",
                url,
                {"Authorization": f"Bearer {token}", "Accept": "application/json"},
                None,
                self.timeout,
            )
        if status != 200:
            raise GraphAPIError(status, f"Failed to fetch folder {folder!r}", body)

        raw_items = json.loads(body).get("value", [])
        messages: List[MailMessage] = []
        for item in raw_items:
            sender_addr = (
                item.get("from", {}).get("emailAddress", {}).get("address", "")
                if isinstance(item.get("from"), dict)
                else ""
            )
            body_obj = item.get("body") if isinstance(item.get("body"), dict) else {}
            content_type = str(body_obj.get("contentType", "text")).lower()
            raw_content = str(body_obj.get("content", ""))
            plain_body = strip_html(raw_content) if content_type == "html" else _WHITESPACE_RE.sub(" ", raw_content).strip()
            messages.append(
                MailMessage(
                    message_id=str(item.get("id", "")),
                    folder=folder,
                    subject=str(item.get("subject") or ""),
                    sender=str(sender_addr),
                    received_at=parse_iso_datetime(item.get("receivedDateTime")),
                    body_text=plain_body,
                    body_preview=str(item.get("bodyPreview") or ""),
                )
            )
        return messages

    def fetch_recent(
        self,
        *,
        folders: Sequence[str] = ("inbox", "junkemail"),
        top: int = 10,
    ) -> List[MailMessage]:
        """Fetch messages across multiple folders (inbox + junkemail by default), newest first."""
        collected: List[MailMessage] = []
        for folder in folders:
            collected.extend(self.list_messages(folder=folder, top=top))
        collected.sort(
            key=lambda m: m.received_at or datetime.min.replace(tzinfo=timezone.utc),
            reverse=True,
        )
        return collected

    def find_latest_otp(
        self,
        *,
        sender_contains: Optional[str] = None,
        subject_contains: Optional[str] = None,
        since: Optional[datetime] = None,
        folders: Sequence[str] = ("inbox", "junkemail"),
        top: int = 10,
        custom_pattern: Optional[str] = None,
    ) -> Optional[Tuple[str, MailMessage]]:
        sender_needle = sender_contains.lower() if sender_contains else None
        subject_needle = subject_contains.lower() if subject_contains else None

        for msg in self.fetch_recent(folders=folders, top=top):
            if since and msg.received_at and msg.received_at < since:
                continue
            if sender_needle and sender_needle not in msg.sender.lower():
                continue
            if subject_needle and subject_needle not in msg.subject.lower():
                continue
            code = extract_otp(
                msg.body_text or msg.body_preview,
                subject=msg.subject,
                custom_pattern=custom_pattern,
            )
            if code:
                return code, msg
        return None

    def wait_for_otp(
        self,
        *,
        timeout_seconds: float = 60.0,
        poll_interval: float = 4.0,
        sender_contains: Optional[str] = None,
        subject_contains: Optional[str] = None,
        since: Optional[datetime] = None,
        folders: Sequence[str] = ("inbox", "junkemail"),
        custom_pattern: Optional[str] = None,
        sleep_fn: Callable[[float], None] = time.sleep,
    ) -> Optional[Tuple[str, MailMessage]]:
        deadline = time.monotonic() + max(timeout_seconds, 0.0)
        while True:
            hit = self.find_latest_otp(
                sender_contains=sender_contains,
                subject_contains=subject_contains,
                since=since,
                folders=folders,
                custom_pattern=custom_pattern,
            )
            if hit:
                return hit
            remaining = deadline - time.monotonic()
            if remaining <= 0:
                return None
            sleep_fn(min(poll_interval, remaining))


def _load_credential_from_args(args: argparse.Namespace) -> AccountCredential:
    if args.account:
        return AccountCredential.parse(args.account, delimiter=args.delimiter, tenant=args.tenant)
    if args.email and args.client_id and args.refresh_token:
        return AccountCredential(
            email=args.email,
            client_id=args.client_id,
            refresh_token=args.refresh_token,
            tenant=args.tenant,
        )
    raise SystemExit("Provide either --account 'email----pass----client_id----refresh_token' or --email/--client-id/--refresh-token")


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="outlook-otp",
        description="Read Outlook / Hotmail OTP verification codes via Microsoft Graph API + OAuth2 Refresh Token.",
    )
    parser.add_argument("--account", help="Combined account string: email----password----client_id----refresh_token")
    parser.add_argument("--delimiter", default="----", help="Field separator for --account (default: '----')")
    parser.add_argument("--email", help="Mailbox address")
    parser.add_argument("--client-id", help="Azure / Microsoft OAuth2 client_id")
    parser.add_argument("--refresh-token", help="OAuth2 refresh_token")
    parser.add_argument("--tenant", default="consumers", choices=("consumers", "common"), help="OAuth2 tenant endpoint")
    parser.add_argument("--sender", help="Filter messages whose sender address contains this substring")
    parser.add_argument("--subject", help="Filter messages whose subject contains this substring")
    parser.add_argument("--regex", help="Custom regex with 1 capture group for OTP extraction")
    parser.add_argument("--folders", default="inbox,junkemail", help="Comma-separated folders to check (default: inbox,junkemail)")
    parser.add_argument("--top", type=int, default=10, help="Messages to fetch per folder (default: 10)")
    parser.add_argument("--wait", type=float, default=0.0, help="Poll up to N seconds for a matching OTP")
    parser.add_argument("--interval", type=float, default=4.0, help="Polling interval in seconds (default: 4)")
    parser.add_argument("--list", action="store_true", help="List recent messages instead of extracting OTP")
    parser.add_argument("--json", action="store_true", help="Output structured JSON")
    return parser


def main(argv: Optional[Sequence[str]] = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    cred = _load_credential_from_args(args)
    folders = tuple(f.strip() for f in args.folders.split(",") if f.strip()) or ("inbox", "junkemail")
    client = MicrosoftGraphClient(cred)

    try:
        if args.list:
            msgs = client.fetch_recent(folders=folders, top=args.top)
            if args.json:
                print(
                    json.dumps(
                        [
                            {
                                "folder": m.folder,
                                "sender": m.sender,
                                "subject": m.subject,
                                "received_at": m.received_at.isoformat() if m.received_at else None,
                                "preview": m.body_preview[:160],
                            }
                            for m in msgs
                        ],
                        ensure_ascii=False,
                        indent=2,
                    )
                )
            else:
                for m in msgs:
                    ts = m.received_at.isoformat() if m.received_at else "-"
                    print(f"[{m.folder}] {ts} | {m.sender} | {m.subject}")
            return 0

        if args.wait > 0:
            hit = client.wait_for_otp(
                timeout_seconds=args.wait,
                poll_interval=args.interval,
                sender_contains=args.sender,
                subject_contains=args.subject,
                folders=folders,
                custom_pattern=args.regex,
            )
        else:
            hit = client.find_latest_otp(
                sender_contains=args.sender,
                subject_contains=args.subject,
                folders=folders,
                top=args.top,
                custom_pattern=args.regex,
            )

        if not hit:
            if args.json:
                print(json.dumps({"found": False, "otp": None}))
            else:
                print("No matching OTP found.", file=sys.stderr)
            return 1

        code, msg = hit
        if args.json:
            print(
                json.dumps(
                    {
                        "found": True,
                        "otp": code,
                        "folder": msg.folder,
                        "sender": msg.sender,
                        "subject": msg.subject,
                        "received_at": msg.received_at.isoformat() if msg.received_at else None,
                    },
                    ensure_ascii=False,
                )
            )
        else:
            print(code)
        return 0
    except GraphAPIError as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
