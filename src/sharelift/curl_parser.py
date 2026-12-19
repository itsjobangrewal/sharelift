"""Parse SharePoint _api/v2.0 cURL commands and URLs without leaking tokens."""

from __future__ import annotations

import base64
import json
import re
from dataclasses import dataclass
from urllib.parse import parse_qs, urlparse

_DRIVE_URL_RE = re.compile(
    r"(https?://[^\s'\"<>]+?/_api/v2\.0/drives/[^/?#\s'\"<>]+)"
    r"(?:/items/([^/?#\s'\"<>]+))?"
    r"([^\s'\"<>]*)",
    re.IGNORECASE,
)

_BEARER_HEADER_RE = re.compile(
    r"(?:-H|--header)\s+['\"]?authorization\s*:\s*bearer\s+([^\s'\"]+)['\"]?",
    re.IGNORECASE,
)

_ACCESS_TOKEN_QUERY_RE = re.compile(
    r"(access_token(?:=|%3d))((?:(?!%26)[^&\s'\"])+)",
    re.IGNORECASE,
)

_AUTH_BEARER_VALUE_RE = re.compile(
    r"(authorization\s*:\s*bearer\s+)([^\s'\",;]+)",
    re.IGNORECASE,
)


def redact_token(token: str) -> str:
    """Return a redacted representation of a bearer/access token."""
    if not token or len(token) <= 10:
        return "<redacted>"
    return f"{token[:4]}...{token[-4:]}"


def sanitize_text(text: str, token: str | None = None) -> str:
    """Ensure raw access tokens are never leaked in logs, manifests, or CLI output."""
    sanitized = _ACCESS_TOKEN_QUERY_RE.sub(r"\1<redacted>", text)
    sanitized = _AUTH_BEARER_VALUE_RE.sub(r"\1<redacted>", sanitized)
    if token:
        sanitized = sanitized.replace(token, redact_token(token))
    return sanitized


@dataclass(slots=True)
class CurlTarget:
    """Parsed SharePoint v2.0 drive target and access token."""

    drive_base: str
    item_id: str
    token: str
    expires_at: int | None = None

    def __repr__(self) -> str:
        return (
            f"CurlTarget(drive_base={self.drive_base!r}, "
            f"item_id={self.item_id!r}, "
            f"token={redact_token(self.token)!r}, "
            f"expires_at={self.expires_at!r})"
        )


def _normalize_curl_text(raw: str) -> str:
    """Collapse bash (\\) and Windows CMD (^) line continuations and CMD escapes."""
    # Remove line continuations: trailing \ or ^ before newline
    text = re.sub(r"[\\^]\s*\r?\n", " ", raw.strip())
    # Unescape common Windows CMD caret-escaped characters (^&, ^=, ^?, ^%, ^")
    text = re.sub(r'\^([&=?%"])', r"\1", text)
    return text


def _extract_jwt_exp(token: str) -> int | None:
    """Decode base64url JWT/v1 payload segment to extract the `exp` timestamp if present."""
    parts = token.split(".")
    if len(parts) < 2:
        return None

    # Standard JWT/v1 tokens put claims in parts[1]
    for segment in (parts[1], parts[0]):
        if not segment:
            continue
        try:
            padded = segment + "=" * (-len(segment) % 4)
            decoded = base64.urlsafe_b64decode(padded.encode("ascii"))
            payload = json.loads(decoded.decode("utf-8"))
        except Exception:
            continue
        if isinstance(payload, dict) and "exp" in payload:
            try:
                return int(payload["exp"])
            except (TypeError, ValueError):
                return None
    return None


def parse_curl_or_url(raw: str) -> CurlTarget:
    """Extract SharePoint v2.0 drive_base, item_id, token, and exp from a URL or cURL command."""
    if not raw or not raw.strip():
        raise ValueError("Input cURL command or URL is empty.")

    normalized = _normalize_curl_text(raw)
    match = _DRIVE_URL_RE.search(normalized)
    if not match:
        raise ValueError(
            "Could not find a SharePoint '_api/v2.0/drives/<driveId>' URL in the input."
        )

    drive_base = match.group(1).rstrip("/")
    tail = match.group(3) or ""
    if re.match(r"^/root:", tail, re.IGNORECASE):
        raise ValueError(
            "Path-addressed SharePoint URLs ('/root:/path:/...') are not supported; "
            "use an '/items/<id>/children' or '/root/children' URL instead."
        )
    item_id = match.group(2) or "root"
    full_url = match.group(0)

    parsed = urlparse(full_url)
    query = parse_qs(parsed.query)
    token_values = query.get("access_token")
    token = token_values[0] if token_values and token_values[0] else ""

    if not token:
        header_match = _BEARER_HEADER_RE.search(normalized)
        if header_match:
            token = header_match.group(1).strip()

    if not token:
        raise ValueError(
            "Could not find 'access_token' query parameter or Authorization Bearer header."
        )

    expires_at = _extract_jwt_exp(token)
    return CurlTarget(
        drive_base=drive_base,
        item_id=item_id,
        token=token,
        expires_at=expires_at,
    )
