"""HTTP client for SharePoint / OneDrive for Business _api/v2.0 drives."""

from __future__ import annotations

import random
import threading
import time
from collections.abc import Callable
from datetime import datetime, timezone
from email.utils import parsedate_to_datetime
from typing import Any
from urllib.parse import parse_qsl, quote, urlencode, urlparse, urlunparse

import requests
from requests.adapters import HTTPAdapter

from sharelift.curl_parser import sanitize_text

_RETRY_AFTER_MAX_DELAY = 120.0


def _ensure_access_token(url: str, token: str, replace: bool = False) -> str:
    """Attach or replace access_token query parameter on a URL."""
    parsed = urlparse(url)
    params = parse_qsl(parsed.query, keep_blank_values=True)
    if not replace and any(k == "access_token" and v for k, v in params):
        return url
    params = [(k, v) for k, v in params if k != "access_token"]
    params.append(("access_token", token))
    return urlunparse(parsed._replace(query=urlencode(params)))


def _extract_access_token(url: str) -> str | None:
    """Extract access_token query parameter from a URL if present."""
    for k, v in parse_qsl(urlparse(url).query, keep_blank_values=True):
        if k == "access_token" and v:
            return v
    return None


def _retry_delay(
    response: requests.Response | None, attempt: int, base_delay: float = 1.0
) -> float:
    """Compute retry delay from Retry-After header or exponential backoff with jitter."""
    delay: float | None = None
    if response is not None:
        retry_after = response.headers.get("Retry-After")
        if retry_after:
            raw = retry_after.strip()
            try:
                delay = max(0.0, float(raw))
            except ValueError:
                try:
                    target = parsedate_to_datetime(raw)
                    if target.tzinfo is None:
                        target = target.replace(tzinfo=timezone.utc)
                    delay = max(0.0, (target - datetime.now(timezone.utc)).total_seconds())
                except (TypeError, ValueError, OverflowError):
                    delay = None
            if delay is not None:
                delay = min(_RETRY_AFTER_MAX_DELAY, delay)
    if delay is None:
        delay = min(60.0, base_delay * (2**attempt))
    jitter = random.uniform(0.0, min(1.0, delay * 0.1))
    return delay + jitter


class SharePointV2Client:
    """Client for SharePoint _api/v2.0/drives/<driveId> endpoints."""

    def __init__(
        self,
        drive_base: str,
        token: str,
        timeout: float = 60.0,
        pool_size: int = 16,
        max_retries: int = 5,
        proxy: str | None = None,
        token_refresher: Callable[[], str] | None = None,
    ) -> None:
        self.drive_base = drive_base.rstrip("/")
        self.token = token
        self.timeout = timeout
        self.max_retries = max_retries
        self.token_refresher = token_refresher
        self._token_lock = threading.Lock()

        self.session = requests.Session()
        if proxy:
            self.session.proxies = {"http": proxy, "https": proxy}
        adapter = HTTPAdapter(pool_connections=pool_size, pool_maxsize=pool_size)
        self.session.mount("https://", adapter)
        self.session.mount("http://", adapter)

    def close(self) -> None:
        """Close the underlying HTTP session."""
        self.session.close()

    def __enter__(self) -> SharePointV2Client:
        return self

    def __exit__(self, *args: object) -> None:
        self.close()

    def get_token(self) -> str:
        """Thread-safely return the active access token."""
        with self._token_lock:
            return self.token

    def update_token(self, new_token: str) -> None:
        """Thread-safely replace the active access token."""
        with self._token_lock:
            self.token = new_token.strip()

    def refresh_token_once(self, failed_token: str) -> bool:
        """Invoke token_refresher once if self.token still matches failed_token."""
        if self.token_refresher is None:
            return False
        with self._token_lock:
            if self.token != failed_token:
                return True
            new_token = self.token_refresher()
            cleaned = new_token.strip() if isinstance(new_token, str) else ""
            if not cleaned or cleaned == failed_token:
                return False
            self.token = cleaned
            return True

    def _get_json(self, url: str, params: dict[str, Any] | None = None) -> dict[str, Any]:
        """Perform a GET request with retries on 429/5xx and optional 401 token refresh."""
        last_exc: Exception | None = None
        refreshed_auth = False
        current_url = url
        current_params = dict(params) if params is not None else None

        for attempt in range(self.max_retries + 1):
            try:
                resp = self.session.get(
                    current_url, params=current_params, timeout=self.timeout
                )
            except requests.RequestException as exc:
                last_exc = exc
                if attempt >= self.max_retries:
                    raise
                time.sleep(_retry_delay(None, attempt))
                continue

            if resp.status_code == 401 and not refreshed_auth and self.token_refresher:
                used_token = (
                    str(current_params.get("access_token") or "")
                    if current_params is not None
                    else (_extract_access_token(current_url) or self.get_token())
                )
                if self.refresh_token_once(used_token):
                    refreshed_auth = True
                    fresh = self.get_token()
                    if current_params is not None:
                        current_params["access_token"] = fresh
                    else:
                        current_url = _ensure_access_token(current_url, fresh, replace=True)
                    continue

            if resp.status_code == 429 or 500 <= resp.status_code < 600:
                if attempt >= self.max_retries:
                    resp.raise_for_status()
                time.sleep(_retry_delay(resp, attempt))
                continue

            resp.raise_for_status()
            try:
                return resp.json()
            except ValueError as exc:
                safe_url = sanitize_text(current_url, self.get_token())
                content_type = resp.headers.get("Content-Type", "unknown")
                raise RuntimeError(
                    f"Received non-JSON response (HTTP {resp.status_code}, "
                    f"Content-Type: {content_type}) from {safe_url}"
                ) from exc

        if last_exc is not None:
            raise last_exc
        raise RuntimeError("Unexpected retry loop exit")  # pragma: no cover

    def list_children(self, item_id: str, top: int = 200) -> list[dict[str, Any]]:
        """List all children of a folder item, following @odata.nextLink pagination."""
        if item_id == "root":
            url = f"{self.drive_base}/root/children"
        else:
            encoded_id = quote(item_id, safe="")
            url = f"{self.drive_base}/items/{encoded_id}/children"

        token_now = self.get_token()
        params: dict[str, Any] | None = {"access_token": token_now, "$top": top}
        items: list[dict[str, Any]] = []

        while url:
            data = self._get_json(url, params=params)
            params = None  # nextLink already carries query params
            value = data.get("value", [])
            if isinstance(value, list):
                items.extend(value)
            next_link = data.get("@odata.nextLink")
            token_now = self.get_token()
            url = _ensure_access_token(next_link, token_now, replace=True) if next_link else ""

        return items

    def get_download_url(self, item_id: str) -> str | None:
        """Fetch fresh @content.downloadUrl for an item."""
        encoded_id = quote(item_id, safe="")
        url = f"{self.drive_base}/items/{encoded_id}"
        token_now = self.get_token()
        data = self._get_json(url, params={"access_token": token_now})
        download_url = data.get("@content.downloadUrl")
        return str(download_url) if download_url else None

    def walk_tree(
        self, root_item_id: str = "root", skip_onenote: bool = False
    ) -> tuple[list[dict[str, Any]], int, int]:
        """Iterative DFS returning (file_entries, folder_count, total_bytes)."""
        file_entries: list[dict[str, Any]] = []
        folder_count = 0
        total_bytes = 0

        visited_ids: set[str] = set()
        stack: list[tuple[str, str]] = [(root_item_id, "")]
        while stack:
            current_id, prefix = stack.pop()
            if current_id in visited_ids:
                continue
            visited_ids.add(current_id)
            children = self.list_children(current_id)

            subfolders: list[tuple[str, str]] = []
            for item in children:
                name = item.get("name") or item.get("id", "unnamed")
                rel_path = f"{prefix}/{name}" if prefix else name

                if "folder" in item:
                    pkg_meta = item.get("package")
                    pkg_type = pkg_meta.get("type") if isinstance(pkg_meta, dict) else None
                    if skip_onenote and pkg_type == "oneNote":
                        continue
                    folder_count += 1
                    item_id = item.get("id")
                    if item_id:
                        item_id_str = str(item_id)
                        if item_id_str not in visited_ids:
                            subfolders.append((item_id_str, rel_path))
                else:
                    size = int(item.get("size") or 0)
                    total_bytes += size
                    file_meta = item.get("file")
                    hashes = (
                        file_meta.get("hashes", {})
                        if isinstance(file_meta, dict)
                        else {}
                    )
                    pkg_meta = item.get("package")
                    pkg_type = pkg_meta.get("type") if isinstance(pkg_meta, dict) else None
                    is_onenote = bool(
                        pkg_type == "oneNote"
                        or str(name).lower().endswith((".one", ".onetoc2"))
                    )
                    file_entries.append(
                        {
                            "id": item.get("id"),
                            "rel_path": rel_path,
                            "size": size,
                            "download_url": item.get("@content.downloadUrl"),
                            "hashes": hashes if isinstance(hashes, dict) else {},
                            "is_onenote": is_onenote,
                        }
                    )

            for sub in reversed(subfolders):
                stack.append(sub)

        return file_entries, folder_count, total_bytes
