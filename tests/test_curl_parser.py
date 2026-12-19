"""Tests for sharelift.curl_parser."""

from __future__ import annotations

import base64
import json

import pytest

from sharelift.curl_parser import CurlTarget, parse_curl_or_url, redact_token


def _make_jwt(payload: dict[str, object]) -> str:
    header = base64.urlsafe_b64encode(b'{"alg":"RS256","typ":"JWT"}').rstrip(b"=").decode("ascii")
    body = (
        base64.urlsafe_b64encode(json.dumps(payload).encode("utf-8")).rstrip(b"=").decode("ascii")
    )
    return f"{header}.{body}.signature_part_12345"


def test_parse_raw_url_with_default_root_item_id() -> None:
    token = _make_jwt({"exp": 1893456000, "sub": "user1"})
    url = (
        "https://contoso.sharepoint.com/sites/team/_api/v2.0/drives/drive-abc-123"
        f"/root/children?access_token={token}&$top=200"
    )
    target = parse_curl_or_url(url)

    assert target.drive_base == "https://contoso.sharepoint.com/sites/team/_api/v2.0/drives/drive-abc-123"
    assert target.item_id == "root"
    assert target.token == token
    assert target.expires_at == 1893456000


def test_parse_raw_url_with_explicit_item_id() -> None:
    token = "tok_1234567890_abcdef"
    url = (
        "https://contoso.sharepoint.com/_api/v2.0/drives/d1/items/ITEM_99/children"
        f"?access_token={token}"
    )
    target = parse_curl_or_url(url)

    assert target.drive_base == "https://contoso.sharepoint.com/_api/v2.0/drives/d1"
    assert target.item_id == "ITEM_99"
    assert target.token == token
    assert target.expires_at is None


def test_parse_multiline_bash_curl_with_backslash_continuations() -> None:
    token = _make_jwt({"exp": 1767225600})
    bash_curl = (
        "curl 'https://tenant.sharepoint.com/personal/user/_api/v2.0/drives/drv1"
        f"/items/folder42/children?access_token={token}&$top=200' \\\n"
        "  -H 'Accept: application/json' \\\n"
        "  --compressed"
    )
    target = parse_curl_or_url(bash_curl)

    assert target.drive_base == "https://tenant.sharepoint.com/personal/user/_api/v2.0/drives/drv1"
    assert target.item_id == "folder42"
    assert target.token == token
    assert target.expires_at == 1767225600


def test_parse_multiline_windows_cmd_curl_with_caret_continuations() -> None:
    token = _make_jwt({"exp": 1800000000})
    cmd_curl = (
        'curl "https://tenant.sharepoint.com/_api/v2.0/drives/drv-win'
        f'/root/children^?access_token^={token}^&$top^=200" ^\r\n'
        '  -H "Accept: application/json"'
    )
    target = parse_curl_or_url(cmd_curl)

    assert target.drive_base == "https://tenant.sharepoint.com/_api/v2.0/drives/drv-win"
    assert target.item_id == "root"
    assert target.token == token
    assert target.expires_at == 1800000000


def test_parse_curl_with_bearer_header_fallback() -> None:
    token = _make_jwt({"exp": 1750000000})
    curl_cmd = (
        "curl 'https://tenant.sharepoint.com/_api/v2.0/drives/drv-hdr/root/children' \\\n"
        f"  -H 'Authorization: Bearer {token}'"
    )
    target = parse_curl_or_url(curl_cmd)

    assert target.drive_base == "https://tenant.sharepoint.com/_api/v2.0/drives/drv-hdr"
    assert target.item_id == "root"
    assert target.token == token
    assert target.expires_at == 1750000000


def test_redact_token_and_repr_never_leak_raw_token() -> None:
    secret_token = "eyJhbGciOiJSUzI1NiJ9.super_secret_middle_payload_xyz.sig9876"
    assert redact_token(secret_token) == "eyJh...9876"
    assert redact_token("short") == "<redacted>"
    assert redact_token("") == "<redacted>"

    target = CurlTarget(
        drive_base="https://tenant.sharepoint.com/_api/v2.0/drives/drv1",
        item_id="root",
        token=secret_token,
        expires_at=1800000000,
    )
    rendered = repr(target)
    assert secret_token not in rendered
    assert "super_secret_middle_payload_xyz" not in rendered
    assert "eyJh...9876" in rendered


@pytest.mark.parametrize(
    "bad_input",
    [
        "",
        "   \n\t ",
        "https://example.com/not-sharepoint",
        "https://tenant.sharepoint.com/_api/v2.0/drives/drv1/root/children",
    ],
)
def test_parse_curl_or_url_rejects_invalid_inputs(bad_input: str) -> None:
    with pytest.raises(ValueError):
        parse_curl_or_url(bad_input)


def test_parse_windows_cmd_caret_escaped_quotes_bearer_header() -> None:
    token = _make_jwt({"exp": 1800000000})
    cmd_curl = (
        'curl ^"https://tenant.sharepoint.com/_api/v2.0/drives/drv-cmd/root/children^" ^\r\n'
        f'  -H ^"Authorization: Bearer {token}^"'
    )
    target = parse_curl_or_url(cmd_curl)
    assert target.drive_base == "https://tenant.sharepoint.com/_api/v2.0/drives/drv-cmd"
    assert target.item_id == "root"
    assert target.token == token
    assert target.expires_at == 1800000000


def test_parse_curl_rejects_path_addressed_root_url() -> None:
    token = _make_jwt({"exp": 1800000000})
    url = (
        "https://tenant.sharepoint.com/_api/v2.0/drives/drv1"
        f"/root:/Some/Folder/Path:/children?access_token={token}"
    )
    with pytest.raises(ValueError, match="Path-addressed"):
        parse_curl_or_url(url)
