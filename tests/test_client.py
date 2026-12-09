"""Tests for sharelift.client."""

from __future__ import annotations

import json
import threading
from collections.abc import Iterator
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from typing import Any
from urllib.parse import parse_qs, urlparse

import pytest
import requests

from sharelift.client import SharePointV2Client


class _MockSharePointServer:
    def __init__(self) -> None:
        self.requests_log: list[tuple[str, dict[str, list[str]]]] = []
        self.routes: dict[str, list[tuple[int, dict[str, str], dict[str, Any]]]] = {}
        server_ref = self

        class Handler(BaseHTTPRequestHandler):
            def do_GET(self) -> None:  # noqa: N802
                parsed = urlparse(self.path)
                query = parse_qs(parsed.query)
                server_ref.requests_log.append((parsed.path, query))

                queue = server_ref.routes.get(parsed.path)
                if queue:
                    status, headers, body = queue.pop(0) if len(queue) > 1 else queue[0]
                else:
                    status, headers, body = 404, {}, {"error": "not found"}

                payload = json.dumps(body).encode("utf-8")
                self.send_response(status)
                self.send_header("Content-Type", "application/json")
                self.send_header("Content-Length", str(len(payload)))
                for k, v in headers.items():
                    self.send_header(k, v)
                self.end_headers()
                self.wfile.write(payload)

            def log_message(self, format: str, *args: Any) -> None:
                return

        self._httpd = ThreadingHTTPServer(("127.0.0.1", 0), Handler)
        self._thread = threading.Thread(target=self._httpd.serve_forever, daemon=True)
        self._thread.start()

    @property
    def base_url(self) -> str:
        host, port = self._httpd.server_address
        return f"http://{host}:{port}"

    def add_route(
        self,
        path: str,
        responses: list[tuple[int, dict[str, str], dict[str, Any]]],
    ) -> None:
        self.routes[path] = list(responses)

    def close(self) -> None:
        self._httpd.shutdown()
        self._httpd.server_close()


@pytest.fixture
def mock_server() -> Iterator[_MockSharePointServer]:
    srv = _MockSharePointServer()
    try:
        yield srv
    finally:
        srv.close()


def test_list_children_follows_next_link_and_reattaches_access_token(
    mock_server: _MockSharePointServer,
) -> None:
    drive_base = f"{mock_server.base_url}/_api/v2.0/drives/drv1"
    next_link = f"{drive_base}/root/children?skiptoken=page2"

    mock_server.add_route(
        "/_api/v2.0/drives/drv1/root/children",
        [
            (
                200,
                {},
                {
                    "value": [{"id": "f1", "name": "a.txt", "size": 10}],
                    "@odata.nextLink": next_link,
                },
            ),
            (
                200,
                {},
                {
                    "value": [{"id": "f2", "name": "b.txt", "size": 20}],
                },
            ),
        ],
    )

    client = SharePointV2Client(drive_base=drive_base, token="tok_secret_123456")
    items = client.list_children("root", top=1)

    assert [item["id"] for item in items] == ["f1", "f2"]
    assert len(mock_server.requests_log) == 2
    assert mock_server.requests_log[0][1]["access_token"] == ["tok_secret_123456"]
    assert mock_server.requests_log[1][1]["skiptoken"] == ["page2"]
    assert mock_server.requests_log[1][1]["access_token"] == ["tok_secret_123456"]


def test_get_download_url_returns_url_or_none(
    mock_server: _MockSharePointServer,
) -> None:
    drive_base = f"{mock_server.base_url}/_api/v2.0/drives/drv1"
    mock_server.add_route(
        "/_api/v2.0/drives/drv1/items/item-1",
        [(200, {}, {"id": "item-1", "@content.downloadUrl": "https://cdn.example/dl/1"})],
    )
    mock_server.add_route(
        "/_api/v2.0/drives/drv1/items/item-2",
        [(200, {}, {"id": "item-2"})],
    )

    client = SharePointV2Client(drive_base=drive_base, token="tok_abc")
    assert client.get_download_url("item-1") == "https://cdn.example/dl/1"
    assert client.get_download_url("item-2") is None


def test_walk_tree_nested_folders(mock_server: _MockSharePointServer) -> None:
    drive_base = f"{mock_server.base_url}/_api/v2.0/drives/drv1"
    mock_server.add_route(
        "/_api/v2.0/drives/drv1/root/children",
        [
            (
                200,
                {},
                {
                    "value": [
                        {"id": "dir-a", "name": "docs", "folder": {"childCount": 2}},
                        {
                            "id": "file-root",
                            "name": "readme.md",
                            "size": 100,
                            "@content.downloadUrl": "https://cdn.example/readme",
                        },
                    ]
                },
            )
        ],
    )
    mock_server.add_route(
        "/_api/v2.0/drives/drv1/items/dir-a/children",
        [
            (
                200,
                {},
                {
                    "value": [
                        {"id": "dir-b", "name": "nested", "folder": {"childCount": 1}},
                        {
                            "id": "file-a1",
                            "name": "notes.txt",
                            "size": 250,
                            "@content.downloadUrl": "https://cdn.example/notes",
                        },
                    ]
                },
            )
        ],
    )
    mock_server.add_route(
        "/_api/v2.0/drives/drv1/items/dir-b/children",
        [
            (
                200,
                {},
                {
                    "value": [
                        {
                            "id": "file-b1",
                            "name": "deep.bin",
                            "size": 500,
                            "@content.downloadUrl": "https://cdn.example/deep",
                            "file": {"hashes": {"sha256Hash": "ABCD"}},
                        }
                    ]
                },
            )
        ],
    )

    client = SharePointV2Client(drive_base=drive_base, token="tok_walk")
    files, folder_count, total_bytes = client.walk_tree("root")

    assert folder_count == 2
    assert total_bytes == 850
    assert files == [
        {
            "id": "file-root",
            "rel_path": "readme.md",
            "size": 100,
            "download_url": "https://cdn.example/readme",
            "hashes": {},
            "is_onenote": False,
        },
        {
            "id": "file-a1",
            "rel_path": "docs/notes.txt",
            "size": 250,
            "download_url": "https://cdn.example/notes",
            "hashes": {},
            "is_onenote": False,
        },
        {
            "id": "file-b1",
            "rel_path": "docs/nested/deep.bin",
            "size": 500,
            "download_url": "https://cdn.example/deep",
            "hashes": {"sha256Hash": "ABCD"},
            "is_onenote": False,
        },
    ]


def test_retries_on_429_retry_after_and_5xx(
    mock_server: _MockSharePointServer,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    sleep_calls: list[float] = []
    monkeypatch.setattr("sharelift.client.time.sleep", sleep_calls.append)

    drive_base = f"{mock_server.base_url}/_api/v2.0/drives/drv1"
    mock_server.add_route(
        "/_api/v2.0/drives/drv1/items/item-retry",
        [
            (429, {"Retry-After": "2"}, {"error": "throttled"}),
            (503, {}, {"error": "unavailable"}),
            (200, {}, {"id": "item-retry", "@content.downloadUrl": "https://cdn.example/ok"}),
        ],
    )

    client = SharePointV2Client(drive_base=drive_base, token="tok_retry", max_retries=3)
    url = client.get_download_url("item-retry")

    assert url == "https://cdn.example/ok"
    assert len(sleep_calls) == 2
    assert sleep_calls[0] == 2.0
    assert sleep_calls[1] >= 1.0


def test_raises_after_exhausting_retries(
    mock_server: _MockSharePointServer,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setattr("sharelift.client.time.sleep", lambda _: None)

    drive_base = f"{mock_server.base_url}/_api/v2.0/drives/drv1"
    mock_server.add_route(
        "/_api/v2.0/drives/drv1/items/item-fail",
        [
            (502, {}, {"error": "bad gateway"}),
            (502, {}, {"error": "bad gateway"}),
            (502, {}, {"error": "bad gateway"}),
        ],
    )

    client = SharePointV2Client(drive_base=drive_base, token="tok_fail", max_retries=2)
    with pytest.raises(requests.HTTPError):
        client.get_download_url("item-fail")


def test_walk_tree_detects_onenote_items(mock_server: _MockSharePointServer) -> None:
    drive_base = f"{mock_server.base_url}/_api/v2.0/drives/drv1"
    mock_server.add_route(
        "/_api/v2.0/drives/drv1/root/children",
        [
            (
                200,
                {},
                {
                    "value": [
                        {
                            "id": "nb1",
                            "name": "Notebook",
                            "size": 128,
                            "package": {"type": "oneNote"},
                        },
                        {
                            "id": "sec1",
                            "name": "Section.one",
                            "size": 64,
                        },
                        {
                            "id": "doc1",
                            "name": "Report.pdf",
                            "size": 256,
                        },
                    ]
                },
            )
        ],
    )

    client = SharePointV2Client(drive_base=drive_base, token="tok_on")
    files, _folders, _total = client.walk_tree("root")
    by_id = {f["id"]: f for f in files}
    assert by_id["nb1"]["is_onenote"] is True
    assert by_id["sec1"]["is_onenote"] is True
    assert by_id["doc1"]["is_onenote"] is False


def test_client_proxy_and_401_token_refresher(mock_server: _MockSharePointServer) -> None:
    drive_base = f"{mock_server.base_url}/_api/v2.0/drives/drv1"
    mock_server.add_route(
        "/_api/v2.0/drives/drv1/items/item-auth",
        [
            (401, {}, {"error": "expired"}),
            (200, {}, {"id": "item-auth", "@content.downloadUrl": "https://cdn.example/fresh"}),
        ],
    )

    refresher_calls = 0

    def _refresh() -> str:
        nonlocal refresher_calls
        refresher_calls += 1
        return "tok_refreshed_new"

    client = SharePointV2Client(
        drive_base=drive_base,
        token="tok_old",
        proxy="http://127.0.0.1:8888",
        token_refresher=_refresh,
    )
    assert client.session.proxies == {
        "http": "http://127.0.0.1:8888",
        "https": "http://127.0.0.1:8888",
    }
    # Clear proxies before hitting local mock_server directly
    client.session.proxies = {}

    url = client.get_download_url("item-auth")
    assert url == "https://cdn.example/fresh"
    assert refresher_calls == 1
    assert client.token == "tok_refreshed_new"
    assert mock_server.requests_log[0][1]["access_token"] == ["tok_old"]
    assert mock_server.requests_log[1][1]["access_token"] == ["tok_refreshed_new"]
