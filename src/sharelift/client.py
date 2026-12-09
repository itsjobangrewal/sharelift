"""HTTP client for SharePoint / OneDrive for Business _api/v2.0 drives."""

from __future__ import annotations

import time
from typing import Any
from urllib.parse import parse_qsl, urlencode, urlparse, urlunparse

import requests
from requests.adapters import HTTPAdapter


def _ensure_access_token(url: str, token: str) -> str:
    """Attach access_token query parameter to a URL if not already present."""
    parsed = urlparse(url)
    params = parse_qsl(parsed.query, keep_blank_values=True)
    if any(k == "access_token" and v for k, v in params):
        return url
    params = [(k, v) for k, v in params if k != "access_token"]
    params.append(("access_token", token))
    return urlunparse(parsed._replace(query=urlencode(params)))


def _retry_delay(
    response: requests.Response | None, attempt: int, base_delay: float = 1.0
) -> float:
    """Compute retry delay from Retry-After header or exponential backoff."""
    if response is not None:
        retry_after = response.headers.get("Retry-After")
        if retry_after:
            try:
                return max(0.0, float(retry_after))
            except ValueError:
                pass
    return min(60.0, base_delay * (2**attempt))


class SharePointV2Client:
    """Client for SharePoint _api/v2.0/drives/<driveId> endpoints."""

    def __init__(
        self,
        drive_base: str,
        token: str,
        timeout: float = 60.0,
        pool_size: int = 16,
        max_retries: int = 5,
    ) -> None:
        self.drive_base = drive_base.rstrip("/")
        self.token = token
        self.timeout = timeout
        self.max_retries = max_retries

        self.session = requests.Session()
        adapter = HTTPAdapter(pool_connections=pool_size, pool_maxsize=pool_size)
        self.session.mount("https://", adapter)
        self.session.mount("http://", adapter)

    def _get_json(self, url: str, params: dict[str, Any] | None = None) -> dict[str, Any]:
        """Perform a GET request with retries on 429, 5xx, and transient network errors."""
        last_exc: Exception | None = None
        for attempt in range(self.max_retries + 1):
            try:
                resp = self.session.get(url, params=params, timeout=self.timeout)
            except requests.RequestException as exc:
                last_exc = exc
                if attempt >= self.max_retries:
                    raise
                time.sleep(_retry_delay(None, attempt))
                continue

            if resp.status_code == 429 or 500 <= resp.status_code < 600:
                if attempt >= self.max_retries:
                    resp.raise_for_status()
                time.sleep(_retry_delay(resp, attempt))
                continue

            resp.raise_for_status()
            return resp.json()

        if last_exc is not None:
            raise last_exc
        raise RuntimeError("Unexpected retry loop exit")  # pragma: no cover

    def list_children(self, item_id: str, top: int = 200) -> list[dict[str, Any]]:
        """List all children of a folder item, following @odata.nextLink pagination."""
        if item_id == "root":
            url = f"{self.drive_base}/root/children"
        else:
            url = f"{self.drive_base}/items/{item_id}/children"

        params: dict[str, Any] | None = {"access_token": self.token, "$top": top}
        items: list[dict[str, Any]] = []

        while url:
            data = self._get_json(url, params=params)
            params = None  # nextLink already carries query params
            value = data.get("value", [])
            if isinstance(value, list):
                items.extend(value)
            next_link = data.get("@odata.nextLink")
            url = _ensure_access_token(next_link, self.token) if next_link else ""

        return items

    def get_download_url(self, item_id: str) -> str | None:
        """Fetch fresh @content.downloadUrl for an item."""
        url = f"{self.drive_base}/items/{item_id}"
        data = self._get_json(url, params={"access_token": self.token})
        download_url = data.get("@content.downloadUrl")
        return str(download_url) if download_url else None

    def walk_tree(self, root_item_id: str = "root") -> tuple[list[dict[str, Any]], int, int]:
        """Iterative DFS returning (file_entries, folder_count, total_bytes)."""
        file_entries: list[dict[str, Any]] = []
        folder_count = 0
        total_bytes = 0

        stack: list[tuple[str, str]] = [(root_item_id, "")]
        while stack:
            current_id, prefix = stack.pop()
            children = self.list_children(current_id)

            subfolders: list[tuple[str, str]] = []
            for item in children:
                name = item.get("name") or item.get("id", "unnamed")
                rel_path = f"{prefix}/{name}" if prefix else name

                if "folder" in item:
                    folder_count += 1
                    item_id = item.get("id")
                    if item_id:
                        subfolders.append((str(item_id), rel_path))
                else:
                    size = int(item.get("size") or 0)
                    total_bytes += size
                    file_meta = item.get("file")
                    hashes = (
                        file_meta.get("hashes", {})
                        if isinstance(file_meta, dict)
                        else {}
                    )
                    file_entries.append(
                        {
                            "id": item.get("id"),
                            "rel_path": rel_path,
                            "size": size,
                            "download_url": item.get("@content.downloadUrl"),
                            "hashes": hashes if isinstance(hashes, dict) else {},
                        }
                    )

            for sub in reversed(subfolders):
                stack.append(sub)

        return file_entries, folder_count, total_bytes
