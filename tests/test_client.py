"""Tests for sharelift.client."""

from __future__ import annotations

import json
import threading
from collections.abc import Iterator
from datetime import datetime, timedelta, timezone
from email.utils import format_datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from typing import Any
from urllib.parse import parse_qs, urlparse

import pytest
import requests

from sharelift.client import SharePointV2Client, _retry_delay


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
    assert 2.0 <= sleep_calls[0] <= 2.2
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


def test_get_token_reflects_update_token() -> None:
    client = SharePointV2Client(
        drive_base="https://example.sharepoint.com/_api/v2.0/drives/drv1",
        token="tok_initial",
    )
    assert client.get_token() == "tok_initial"
    client.update_token("  tok_updated  ")
    assert client.get_token() == "tok_updated"
    assert client.token == "tok_updated"


def test_list_children_replaces_stale_token_in_next_link(
    mock_server: _MockSharePointServer,
) -> None:
    drive_base = f"{mock_server.base_url}/_api/v2.0/drives/drv1"
    next_link = f"{drive_base}/root/children?skiptoken=page2&access_token=tok_stale"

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

    client = SharePointV2Client(drive_base=drive_base, token="tok_current")
    items = client.list_children("root", top=1)

    assert [item["id"] for item in items] == ["f1", "f2"]
    assert mock_server.requests_log[0][1]["access_token"] == ["tok_current"]
    assert mock_server.requests_log[1][1]["access_token"] == ["tok_current"]


def test_walk_tree_skip_onenote_folder_package(mock_server: _MockSharePointServer) -> None:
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
                            "id": "nb-dir",
                            "name": "NotebookDir",
                            "folder": {"childCount": 1},
                            "package": {"type": "oneNote"},
                        },
                        {
                            "id": "normal-dir",
                            "name": "Docs",
                            "folder": {"childCount": 1},
                        },
                    ]
                },
            )
        ],
    )
    mock_server.add_route(
        "/_api/v2.0/drives/drv1/items/nb-dir/children",
        [(200, {}, {"value": [{"id": "nb-child", "name": "page.one", "size": 50}]})],
    )
    mock_server.add_route(
        "/_api/v2.0/drives/drv1/items/normal-dir/children",
        [(200, {}, {"value": [{"id": "doc1", "name": "readme.txt", "size": 100}]})],
    )

    client = SharePointV2Client(drive_base=drive_base, token="tok_on")

    files_skip, folders_skip, _ = client.walk_tree("root", skip_onenote=True)
    assert [f["id"] for f in files_skip] == ["doc1"]
    assert folders_skip == 1
    requested_paths = [p for p, _ in mock_server.requests_log]
    assert "/_api/v2.0/drives/drv1/items/nb-dir/children" not in requested_paths

    files_all, folders_all, _ = client.walk_tree("root", skip_onenote=False)
    assert {f["id"] for f in files_all} == {"doc1", "nb-child"}
    assert folders_all == 2


def test_walk_tree_guards_against_folder_cycles(mock_server: _MockSharePointServer) -> None:
    drive_base = f"{mock_server.base_url}/_api/v2.0/drives/drv1"
    mock_server.add_route(
        "/_api/v2.0/drives/drv1/root/children",
        [
            (
                200,
                {},
                {
                    "value": [
                        {"id": "dir-a", "name": "a", "folder": {"childCount": 1}},
                        {"id": "f-root", "name": "root.txt", "size": 10},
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
                        {"id": "dir-a", "name": "self_loop", "folder": {"childCount": 1}},
                        {"id": "root", "name": "root_loop", "folder": {"childCount": 1}},
                        {"id": "f-a", "name": "a.txt", "size": 20},
                    ]
                },
            )
        ],
    )

    client = SharePointV2Client(drive_base=drive_base, token="tok_cycle")
    files, _folders, total_bytes = client.walk_tree("root")
    assert {f["id"] for f in files} == {"f-root", "f-a"}
    assert total_bytes == 30
    paths = [p for p, _ in mock_server.requests_log]
    assert paths.count("/_api/v2.0/drives/drv1/root/children") == 1
    assert paths.count("/_api/v2.0/drives/drv1/items/dir-a/children") == 1


def test_retry_delay_http_date_and_cap() -> None:
    future_dt = datetime.now(timezone.utc) + timedelta(seconds=30)
    date_resp = requests.Response()
    date_resp.headers["Retry-After"] = format_datetime(future_dt, usegmt=True)
    delay = _retry_delay(date_resp, attempt=0)
    assert 27.0 <= delay <= 35.0

    huge_resp = requests.Response()
    huge_resp.headers["Retry-After"] = "9999"
    capped = _retry_delay(huge_resp, attempt=0)
    assert 120.0 <= capped <= 121.0


def test_client_close_and_context_manager(monkeypatch: pytest.MonkeyPatch) -> None:
    client = SharePointV2Client(
        drive_base="https://tenant.sharepoint.com/_api/v2.0/drives/drv1",
        token="tok_ctx",
    )
    closed = {"count": 0}
    real_close = client.session.close

    def _spy_close() -> None:
        closed["count"] += 1
        real_close()

    monkeypatch.setattr(client.session, "close", _spy_close)
    with client as entered:
        assert entered is client
        assert closed["count"] == 0
    assert closed["count"] == 1


def test_item_id_url_encoded_in_list_children_and_get_download_url(
    mock_server: _MockSharePointServer,
) -> None:
    drive_base = f"{mock_server.base_url}/_api/v2.0/drives/drv1"
    raw_id = "id/with space?x=1#frag"
    encoded_id = "id%2Fwith%20space%3Fx%3D1%23frag"

    client = SharePointV2Client(drive_base=drive_base, token="tok_enc")
    captured_urls: list[str] = []

    class _FakeResp:
        status_code = 200
        headers = {"Content-Type": "application/json"}

        def __init__(self, payload: dict[str, Any]) -> None:
            self._payload = payload

        def raise_for_status(self) -> None:
            return

        def json(self) -> dict[str, Any]:
            return self._payload

    def _fake_get(url: str, params: Any = None, timeout: Any = None) -> _FakeResp:
        captured_urls.append(url)
        if url.endswith("/children"):
            return _FakeResp({"value": []})
        return _FakeResp({"@content.downloadUrl": "https://example.com/dl"})

    client.session.get = _fake_get  # type: ignore[method-assign]
    client.list_children(raw_id)
    dl = client.get_download_url(raw_id)

    assert dl == "https://example.com/dl"
    assert captured_urls[0] == f"{drive_base}/items/{encoded_id}/children"
    assert captured_urls[1] == f"{drive_base}/items/{encoded_id}"


def test_get_json_non_json_200_raises_sanitized_runtime_error() -> None:
    secret_tok = "tok_super_secret_nonjson_999"
    client = SharePointV2Client(
        drive_base="https://tenant.sharepoint.com/_api/v2.0/drives/drv1",
        token=secret_tok,
    )

    class _HtmlResp:
        status_code = 200
        headers = {"Content-Type": "text/html; charset=utf-8"}

        def raise_for_status(self) -> None:
            return

        def json(self) -> Any:
            raise ValueError("No JSON object could be decoded")

    client.session.get = lambda *a, **kw: _HtmlResp()  # type: ignore[method-assign]
    with pytest.raises(RuntimeError, match="non-JSON response") as exc_info:
        client._get_json(
            f"https://tenant.sharepoint.com/_api/v2.0/drives/drv1/root/children"
            f"?access_token={secret_tok}"
        )
    message = str(exc_info.value)
    assert secret_tok not in message
    assert "<redacted>" in message or "tok_..._999" in message
