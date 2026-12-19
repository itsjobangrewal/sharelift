"""Tests for sharelift.sync."""

from __future__ import annotations

import hashlib
import json
import tempfile
import threading
from collections.abc import Iterator
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any
from urllib.parse import urlparse

import pytest
import requests

from sharelift.client import SharePointV2Client
from sharelift.curl_parser import sanitize_text
from sharelift.sync import (
    RateLimiter,
    _matches_entry,
    _safe_dest_path,
    build_tree,
    inspect_tree,
    parse_size,
    retry_failed,
    sync_tree,
)


class _SyncMockServer:
    def __init__(self) -> None:
        self.tree_children: dict[str, list[dict[str, Any]]] = {}
        self.item_refresh: dict[str, str] = {}
        self.file_blobs: dict[str, tuple[int, bytes]] = {}
        self.download_hits: list[str] = []
        self._lock = threading.Lock()
        server_ref = self

        class Handler(BaseHTTPRequestHandler):
            def do_GET(self) -> None:  # noqa: N802
                parsed = urlparse(self.path)
                path = parsed.path

                if path in server_ref.file_blobs:
                    with server_ref._lock:
                        server_ref.download_hits.append(path)
                    status, blob = server_ref.file_blobs[path]
                    self.send_response(status)
                    self.send_header("Content-Length", str(len(blob)))
                    self.end_headers()
                    if blob:
                        self.wfile.write(blob)
                    return

                if path.endswith("/root/children"):
                    body = {"value": server_ref.tree_children.get("root", [])}
                    self._send_json(200, body)
                    return

                if "/items/" in path and path.endswith("/children"):
                    item_id = path.split("/items/")[1].split("/children")[0]
                    body = {"value": server_ref.tree_children.get(item_id, [])}
                    self._send_json(200, body)
                    return

                if "/items/" in path:
                    item_id = path.split("/items/")[1]
                    refreshed = server_ref.item_refresh.get(item_id)
                    if refreshed:
                        self._send_json(200, {"id": item_id, "@content.downloadUrl": refreshed})
                    else:
                        self._send_json(404, {"error": "no download url"})
                    return

                self._send_json(404, {"error": "not found"})

            def _send_json(self, status: int, body: dict[str, Any]) -> None:
                payload = json.dumps(body).encode("utf-8")
                self.send_response(status)
                self.send_header("Content-Type", "application/json")
                self.send_header("Content-Length", str(len(payload)))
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

    def close(self) -> None:
        self._httpd.shutdown()
        self._httpd.server_close()


@pytest.fixture
def sync_server() -> Iterator[_SyncMockServer]:
    srv = _SyncMockServer()
    try:
        yield srv
    finally:
        srv.close()


def test_concurrent_download_and_atomic_part_rename(
    sync_server: _SyncMockServer,
    tmp_path: Path,
) -> None:
    drive_base = f"{sync_server.base_url}/_api/v2.0/drives/drv1"
    blobs = {
        f"f{i}": (f"content-for-file-{i}" * 20).encode("utf-8")
        for i in range(6)
    }
    sync_server.tree_children["root"] = [
        {"id": "sub", "name": "nested", "folder": {"childCount": 3}},
        *[
            {
                "id": f"f{i}",
                "name": f"file{i}.txt",
                "size": len(blobs[f"f{i}"]),
                "@content.downloadUrl": f"{sync_server.base_url}/dl/f{i}",
            }
            for i in range(3)
        ],
    ]
    sync_server.tree_children["sub"] = [
        {
            "id": f"f{i}",
            "name": f"file{i}.txt",
            "size": len(blobs[f"f{i}"]),
            "@content.downloadUrl": f"{sync_server.base_url}/dl/f{i}",
        }
        for i in range(3, 6)
    ]
    for fid, data in blobs.items():
        sync_server.file_blobs[f"/dl/{fid}"] = (200, data)

    client = SharePointV2Client(drive_base=drive_base, token="tok_sync")
    summary = inspect_tree(client, "root")
    assert summary["file_count"] == 6
    assert summary["folder_count"] == 1
    assert summary["total_bytes"] == sum(len(b) for b in blobs.values())

    dest = tmp_path / "out"
    stats = sync_tree(client, str(dest), concurrency=4, chunk_size=32)

    assert stats.total_files == 6
    assert stats.transferred_files == 6
    assert stats.skipped_files == 0
    assert stats.failed_files == 0
    assert stats.transferred_bytes == sum(len(b) for b in blobs.values())
    assert list(dest.rglob("*.part")) == []

    for i in range(3):
        assert (dest / f"file{i}.txt").read_bytes() == blobs[f"f{i}"]
    for i in range(3, 6):
        assert (dest / "nested" / f"file{i}.txt").read_bytes() == blobs[f"f{i}"]


def test_skips_existing_files_with_matching_size(
    sync_server: _SyncMockServer,
    tmp_path: Path,
) -> None:
    drive_base = f"{sync_server.base_url}/_api/v2.0/drives/drv1"
    existing_data = b"already-here"
    new_data = b"brand-new-file"

    dest = tmp_path / "dest"
    dest.mkdir()
    # Same length as existing_data, different marker bytes to prove it wasn't overwritten
    sentinel = b"X" * len(existing_data)
    (dest / "keep.bin").write_bytes(sentinel)

    sync_server.tree_children["root"] = [
        {
            "id": "keep",
            "name": "keep.bin",
            "size": len(existing_data),
            "@content.downloadUrl": f"{sync_server.base_url}/dl/keep",
        },
        {
            "id": "fresh",
            "name": "fresh.bin",
            "size": len(new_data),
            "@content.downloadUrl": f"{sync_server.base_url}/dl/fresh",
        },
    ]
    sync_server.file_blobs["/dl/keep"] = (200, existing_data)
    sync_server.file_blobs["/dl/fresh"] = (200, new_data)

    client = SharePointV2Client(drive_base=drive_base, token="tok_skip")
    stats = sync_tree(client, str(dest))

    assert stats.total_files == 2
    assert stats.skipped_files == 1
    assert stats.transferred_files == 1
    assert (dest / "keep.bin").read_bytes() == sentinel
    assert (dest / "fresh.bin").read_bytes() == new_data
    assert "/dl/keep" not in sync_server.download_hits


@pytest.mark.parametrize("expired_status", [401, 403])
def test_refreshes_expired_download_url_on_401_or_403(
    sync_server: _SyncMockServer,
    tmp_path: Path,
    expired_status: int,
) -> None:
    drive_base = f"{sync_server.base_url}/_api/v2.0/drives/drv1"
    payload = b"refreshed-payload-bytes"

    sync_server.tree_children["root"] = [
        {
            "id": "exp-item",
            "name": "doc.pdf",
            "size": len(payload),
            "@content.downloadUrl": f"{sync_server.base_url}/dl/expired",
        }
    ]
    sync_server.file_blobs["/dl/expired"] = (expired_status, b"expired")
    sync_server.file_blobs["/dl/refreshed"] = (200, payload)
    sync_server.item_refresh["exp-item"] = f"{sync_server.base_url}/dl/refreshed"

    client = SharePointV2Client(drive_base=drive_base, token="tok_refresh")
    dest = tmp_path / "dest"
    stats = sync_tree(client, str(dest))

    assert stats.transferred_files == 1
    assert stats.failed_files == 0
    assert (dest / "doc.pdf").read_bytes() == payload
    assert "/dl/expired" in sync_server.download_hits
    assert "/dl/refreshed" in sync_server.download_hits


def test_dry_run_does_not_download_or_create_files(
    sync_server: _SyncMockServer,
    tmp_path: Path,
) -> None:
    drive_base = f"{sync_server.base_url}/_api/v2.0/drives/drv1"
    sync_server.tree_children["root"] = [
        {
            "id": "item1",
            "name": "report.csv",
            "size": 42,
            "@content.downloadUrl": f"{sync_server.base_url}/dl/item1",
        }
    ]
    sync_server.file_blobs["/dl/item1"] = (200, b"x" * 42)

    events: list[dict[str, Any]] = []
    client = SharePointV2Client(drive_base=drive_base, token="tok_dry")
    dest = tmp_path / "dry_dest"
    stats = sync_tree(client, str(dest), dry_run=True, progress_cb=events.append)

    assert stats.total_files == 1
    assert stats.transferred_files == 0
    assert stats.failed_files == 0
    assert not dest.exists()
    assert sync_server.download_hits == []
    assert events == [{"status": "dry_run", "rel_path": "report.csv", "size": 42}]


def test_failed_manifest_written_on_download_error(
    sync_server: _SyncMockServer,
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setattr("sharelift.sync.time.sleep", lambda _s: None)
    drive_base = f"{sync_server.base_url}/_api/v2.0/drives/drv1"
    sync_server.tree_children["root"] = [
        {
            "id": "bad-item",
            "name": "broken.zip",
            "size": 100,
            "@content.downloadUrl": f"{sync_server.base_url}/dl/broken",
        }
    ]
    sync_server.file_blobs["/dl/broken"] = (500, b"server error")

    manifest = tmp_path / "reports" / "failed.json"
    client = SharePointV2Client(drive_base=drive_base, token="tok_err", max_retries=2)
    stats = sync_tree(client, str(tmp_path / "dest"), failed_manifest=str(manifest))

    assert stats.failed_files == 1
    assert stats.transferred_files == 0
    assert manifest.exists()

    recorded = json.loads(manifest.read_text(encoding="utf-8"))
    assert len(recorded) == 1
    assert recorded[0]["id"] == "bad-item"
    assert recorded[0]["rel_path"] == "broken.zip"
    assert "error" in recorded[0]


def test_include_exclude_glob_filters_in_inspect_and_sync(
    sync_server: _SyncMockServer,
    tmp_path: Path,
) -> None:
    drive_base = f"{sync_server.base_url}/_api/v2.0/drives/drv1"
    sync_server.tree_children["root"] = [
        {"id": "sub", "name": "docs", "folder": {"childCount": 2}},
        {
            "id": "f1",
            "name": "keep.txt",
            "size": 5,
            "@content.downloadUrl": f"{sync_server.base_url}/dl/f1",
        },
        {
            "id": "f2",
            "name": "skip.log",
            "size": 5,
            "@content.downloadUrl": f"{sync_server.base_url}/dl/f2",
        },
    ]
    sync_server.tree_children["sub"] = [
        {
            "id": "f3",
            "name": "guide.txt",
            "size": 7,
            "@content.downloadUrl": f"{sync_server.base_url}/dl/f3",
        },
        {
            "id": "f4",
            "name": "secret.txt",
            "size": 9,
            "@content.downloadUrl": f"{sync_server.base_url}/dl/f4",
        },
    ]
    sync_server.file_blobs["/dl/f1"] = (200, b"hello")
    sync_server.file_blobs["/dl/f2"] = (200, b"loggy")
    sync_server.file_blobs["/dl/f3"] = (200, b"1234567")
    sync_server.file_blobs["/dl/f4"] = (200, b"123456789")

    client = SharePointV2Client(drive_base=drive_base, token="tok_glob")
    # Exclude wins over include when both match (*secret* matches *.txt)
    summary = inspect_tree(
        client,
        include=["*.txt", "docs/*.txt"],
        exclude=["*secret*"],
    )
    assert summary["file_count"] == 2
    assert summary["total_bytes"] == 12

    dest = tmp_path / "filtered"
    stats = sync_tree(
        client,
        str(dest),
        include=["*.txt", "docs/*.txt"],
        exclude=["*secret*"],
    )
    assert stats.total_files == 2
    assert stats.transferred_files == 2
    assert (dest / "keep.txt").read_bytes() == b"hello"
    assert (dest / "docs" / "guide.txt").read_bytes() == b"1234567"
    assert not (dest / "skip.log").exists()
    assert not (dest / "docs" / "secret.txt").exists()


def test_verify_hash_pass_redownload_existing_and_failure_on_mismatch(
    sync_server: _SyncMockServer,
    tmp_path: Path,
) -> None:
    drive_base = f"{sync_server.base_url}/_api/v2.0/drives/drv1"
    good_data = b"verified-sha256-content"
    good_sha256 = hashlib.sha256(good_data).hexdigest().upper()
    sha1_data = b"verified-sha1-content"
    good_sha1 = hashlib.sha1(sha1_data).hexdigest()

    dest = tmp_path / "hash_dest"
    dest.mkdir()
    # Existing file with matching size but wrong content -> must be re-downloaded
    (dest / "stale.bin").write_bytes(b"X" * len(good_data))

    sync_server.tree_children["root"] = [
        {
            "id": "h1",
            "name": "stale.bin",
            "size": len(good_data),
            "@content.downloadUrl": f"{sync_server.base_url}/dl/h1",
            "file": {"hashes": {"sha256Hash": good_sha256}},
        },
        {
            "id": "h2",
            "name": "ok_sha1.bin",
            "size": len(sha1_data),
            "@content.downloadUrl": f"{sync_server.base_url}/dl/h2",
            "file": {"hashes": {"sha1Hash": good_sha1}},
        },
        {
            "id": "h3",
            "name": "corrupt.bin",
            "size": 10,
            "@content.downloadUrl": f"{sync_server.base_url}/dl/h3",
            "file": {"hashes": {"sha256Hash": "0" * 64}},
        },
    ]
    sync_server.file_blobs["/dl/h1"] = (200, good_data)
    sync_server.file_blobs["/dl/h2"] = (200, sha1_data)
    sync_server.file_blobs["/dl/h3"] = (200, b"0123456789")

    client = SharePointV2Client(drive_base=drive_base, token="tok_hash")
    stats = sync_tree(client, str(dest), verify_hash=True)

    assert stats.transferred_files == 2
    assert stats.failed_files == 1
    assert (dest / "stale.bin").read_bytes() == good_data
    assert (dest / "ok_sha1.bin").read_bytes() == sha1_data
    assert not (dest / "corrupt.bin").exists()
    assert stats.failures[0]["rel_path"] == "corrupt.bin"
    assert "Hash mismatch" in stats.failures[0]["error"]


def test_retry_failed_transfers_without_calling_walk_tree(
    sync_server: _SyncMockServer,
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    drive_base = f"{sync_server.base_url}/_api/v2.0/drives/drv1"
    payload = b"recovered-file-bytes"
    expected_sha256 = hashlib.sha256(payload).hexdigest()

    sync_server.item_refresh["retry-1"] = f"{sync_server.base_url}/dl/retry-1"
    sync_server.file_blobs["/dl/retry-1"] = (200, payload)

    manifest = tmp_path / "failed.json"
    manifest.write_text(
        json.dumps(
            [
                {
                    "id": "retry-1",
                    "rel_path": "nested/recovered.bin",
                    "size": len(payload),
                    "hashes": {"sha256Hash": expected_sha256},
                    "error": "previous timeout",
                }
            ]
        ),
        encoding="utf-8",
    )

    client = SharePointV2Client(drive_base=drive_base, token="tok_retry")

    def _boom(*args: Any, **kwargs: Any) -> Any:
        raise AssertionError("walk_tree must not be called by retry_failed")

    monkeypatch.setattr(client, "walk_tree", _boom)

    events: list[dict[str, Any]] = []
    dest = tmp_path / "retry_out"
    stats = retry_failed(
        client,
        str(manifest),
        str(dest),
        verify_hash=True,
        progress_cb=events.append,
    )

    assert stats.total_files == 1
    assert stats.transferred_files == 1
    assert stats.failed_files == 0
    assert (dest / "nested" / "recovered.bin").read_bytes() == payload
    assert len(events) == 1
    assert events[0]["status"] == "transferred"
    assert "mb_per_sec" in events[0]
    assert "eta_seconds" in events[0]


def test_progress_cb_includes_mb_per_sec_and_eta_seconds(
    sync_server: _SyncMockServer,
    tmp_path: Path,
) -> None:
    drive_base = f"{sync_server.base_url}/_api/v2.0/drives/drv1"
    data = b"a" * 2048
    sync_server.tree_children["root"] = [
        {
            "id": "p1",
            "name": "one.bin",
            "size": len(data),
            "@content.downloadUrl": f"{sync_server.base_url}/dl/p1",
        },
        {
            "id": "p2",
            "name": "two.bin",
            "size": len(data),
            "@content.downloadUrl": f"{sync_server.base_url}/dl/p2",
        },
    ]
    sync_server.file_blobs["/dl/p1"] = (200, data)
    sync_server.file_blobs["/dl/p2"] = (200, data)

    events: list[dict[str, Any]] = []
    client = SharePointV2Client(drive_base=drive_base, token="tok_prog")
    stats = sync_tree(client, str(tmp_path / "prog_out"), concurrency=1, progress_cb=events.append)

    assert stats.transferred_files == 2
    assert len(events) == 2
    for ev in events:
        assert ev["status"] == "transferred"
        assert isinstance(ev["mb_per_sec"], float)
        assert isinstance(ev["eta_seconds"], float)
        assert ev["transferred_bytes"] > 0
        assert ev["total_bytes"] == 4096


def test_parse_size_valid_and_invalid() -> None:
    assert parse_size("100") == 100
    assert parse_size("10K") == 10 * 1024
    assert parse_size("50M") == 50 * 1024 * 1024
    assert parse_size("2G") == 2 * 1024**3
    assert parse_size("1.5KB") == int(1.5 * 1024)

    for bad in ("", "-5M", "10XB", "abc"):
        with pytest.raises(ValueError):
            parse_size(bad)


def test_min_size_max_size_skip_onenote_filters(
    sync_server: _SyncMockServer,
    tmp_path: Path,
) -> None:
    drive_base = f"{sync_server.base_url}/_api/v2.0/drives/drv1"
    sync_server.tree_children["root"] = [
        {
            "id": "tiny",
            "name": "tiny.txt",
            "size": 10,
            "@content.downloadUrl": f"{sync_server.base_url}/dl/tiny",
        },
        {
            "id": "mid",
            "name": "mid.bin",
            "size": 500,
            "@content.downloadUrl": f"{sync_server.base_url}/dl/mid",
        },
        {
            "id": "huge",
            "name": "huge.bin",
            "size": 5000,
            "@content.downloadUrl": f"{sync_server.base_url}/dl/huge",
        },
        {
            "id": "nb",
            "name": "Notes.one",
            "size": 400,
            "package": {"type": "oneNote"},
            "@content.downloadUrl": f"{sync_server.base_url}/dl/nb",
        },
    ]
    sync_server.file_blobs["/dl/mid"] = (200, b"M" * 500)

    client = SharePointV2Client(drive_base=drive_base, token="tok_filt")
    ins = inspect_tree(client, min_size=100, max_size=1000, skip_onenote=True)
    assert ins["file_count"] == 1
    assert ins["total_bytes"] == 500

    tree = build_tree(client, min_size=100, max_size=1000, skip_onenote=True)
    assert tree["total_files"] == 1
    assert tree["total_bytes"] == 500

    dest = tmp_path / "filt_out"
    stats = sync_tree(client, str(dest), min_size=100, max_size=1000, skip_onenote=True)
    assert stats.total_files == 1
    assert stats.transferred_files == 1
    assert (dest / "mid.bin").read_bytes() == b"M" * 500
    assert not (dest / "tiny.txt").exists()
    assert not (dest / "huge.bin").exists()
    assert not (dest / "Notes.one").exists()


def test_build_tree_depth_and_top_sorting(sync_server: _SyncMockServer) -> None:
    drive_base = f"{sync_server.base_url}/_api/v2.0/drives/drv1"
    sync_server.tree_children["root"] = [
        {"id": "d_a", "name": "alpha", "folder": {"childCount": 1}},
        {"id": "d_b", "name": "beta", "folder": {"childCount": 1}},
        {
            "id": "f_root",
            "name": "root.txt",
            "size": 50,
            "@content.downloadUrl": f"{sync_server.base_url}/dl/r",
        },
    ]
    sync_server.tree_children["d_a"] = [
        {"id": "d_a2", "name": "deep", "folder": {"childCount": 1}},
    ]
    sync_server.tree_children["d_a2"] = [
        {
            "id": "f_a",
            "name": "big.bin",
            "size": 3000,
            "@content.downloadUrl": f"{sync_server.base_url}/dl/a",
        },
    ]
    sync_server.tree_children["d_b"] = [
        {
            "id": "f_b",
            "name": "med.bin",
            "size": 1000,
            "@content.downloadUrl": f"{sync_server.base_url}/dl/b",
        },
    ]

    client = SharePointV2Client(drive_base=drive_base, token="tok_tree")
    result = build_tree(client, depth=2, top=2)
    assert result["total_files"] == 3
    assert result["total_bytes"] == 4050
    assert len(result["folders"]) == 2
    assert result["folders"][0]["path"] == "alpha/deep"
    assert result["folders"][0]["total_bytes"] == 3000
    assert result["folders"][1]["path"] == "beta"
    assert result["folders"][1]["total_bytes"] == 1000


def test_rate_limiter_and_max_rate_in_sync_tree(
    sync_server: _SyncMockServer,
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    sleep_calls: list[float] = []
    monkeypatch.setattr("sharelift.sync.time.sleep", sleep_calls.append)

    limiter = RateLimiter(1000)
    limiter.acquire(500)
    limiter.acquire(500)
    assert len(sleep_calls) >= 1

    drive_base = f"{sync_server.base_url}/_api/v2.0/drives/drv1"
    payload = b"R" * 1024
    sync_server.tree_children["root"] = [
        {
            "id": "rl1",
            "name": "throttled.bin",
            "size": len(payload),
            "@content.downloadUrl": f"{sync_server.base_url}/dl/rl1",
        }
    ]
    sync_server.file_blobs["/dl/rl1"] = (200, payload)

    client = SharePointV2Client(drive_base=drive_base, token="tok_rl")
    dest = tmp_path / "rl_out"
    stats = sync_tree(client, str(dest), chunk_size=256, max_rate=1024)
    assert stats.transferred_files == 1
    assert (dest / "throttled.bin").read_bytes() == payload


def test_failed_manifest_and_progress_sanitize_tokens(
    sync_server: _SyncMockServer,
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    raw_token = "LITERAL_RAW_TOKEN_987654"
    drive_base = f"{sync_server.base_url}/_api/v2.0/drives/drv1"
    sync_server.tree_children["root"] = [
        {
            "id": "meta-err",
            "name": "meta.bin",
            "size": 10,
            "@content.downloadUrl": None,
        },
        {
            "id": "dl-err",
            "name": "bearer.bin",
            "size": 10,
            "@content.downloadUrl": f"{sync_server.base_url}/dl/bearer-err",
        },
    ]

    client = SharePointV2Client(drive_base=drive_base, token=raw_token, max_retries=0)

    real_get = client.session.get

    def _fail_meta(item_id: str) -> str | None:
        raise requests.HTTPError(
            f"404 for {drive_base}/items/{item_id}?access_token=QUERY_SECRET"
            f"&next=access_token%3DENC_SECRET%26ok=1 raw={raw_token}"
        )

    def _fail_get(url: str, **kwargs: Any) -> Any:
        if "/dl/" not in url:
            return real_get(url, **kwargs)
        raise requests.HTTPError("400 failed Authorization: Bearer BEARER_SECRET")

    monkeypatch.setattr(client, "get_download_url", _fail_meta)
    monkeypatch.setattr(client.session, "get", _fail_get)

    events: list[dict[str, Any]] = []
    manifest = tmp_path / "failed.json"
    stats = sync_tree(
        client,
        str(tmp_path / "dest"),
        concurrency=1,
        failed_manifest=str(manifest),
        progress_cb=events.append,
    )

    assert stats.failed_files == 2
    manifest_text = manifest.read_text(encoding="utf-8")
    for text in (manifest_text, json.dumps(stats.failures), json.dumps(events)):
        assert "QUERY_SECRET" not in text
        assert "ENC_SECRET" not in text
        assert "BEARER_SECRET" not in text
        assert raw_token not in text
        assert "<redacted>" in text

    assert (
        sanitize_text("url?access_token=abc&x=1 Authorization: Bearer xyz")
        == "url?access_token=<redacted>&x=1 Authorization: Bearer <redacted>"
    )


@pytest.mark.parametrize("transient_status", [429, 503])
def test_download_retries_429_and_503_then_succeeds(
    sync_server: _SyncMockServer,
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
    transient_status: int,
) -> None:
    sleeps: list[float] = []
    monkeypatch.setattr("sharelift.sync.time.sleep", sleeps.append)

    drive_base = f"{sync_server.base_url}/_api/v2.0/drives/drv1"
    payload = b"eventual-success-payload"
    sync_server.tree_children["root"] = [
        {
            "id": "flaky",
            "name": "flaky.bin",
            "size": len(payload),
            "@content.downloadUrl": f"{sync_server.base_url}/dl/flaky",
        }
    ]
    client = SharePointV2Client(drive_base=drive_base, token="tok_retry", max_retries=3)

    calls = 0

    class _FakeResp:
        def __init__(self, status: int, body: bytes) -> None:
            self.status_code = status
            self.headers = {"Content-Length": str(len(body))}
            self._body = body
            self.closed = False

        def raise_for_status(self) -> None:
            if self.status_code >= 400:
                raise requests.HTTPError(f"HTTP {self.status_code}")

        def iter_content(self, chunk_size: int = 8192) -> Iterator[bytes]:
            if self._body:
                yield self._body

        def close(self) -> None:
            self.closed = True

        def __enter__(self) -> _FakeResp:
            return self

        def __exit__(self, *args: Any) -> None:
            self.close()

    real_get = client.session.get

    def _fake_get(url: str, **kwargs: Any) -> Any:
        if "/dl/" not in url:
            return real_get(url, **kwargs)
        nonlocal calls
        calls += 1
        if calls == 1:
            return _FakeResp(transient_status, b"busy")
        return _FakeResp(200, payload)

    monkeypatch.setattr(client.session, "get", _fake_get)

    dest = tmp_path / "retry_dest"
    stats = sync_tree(client, str(dest))
    assert stats.transferred_files == 1
    assert stats.failed_files == 0
    assert (dest / "flaky.bin").read_bytes() == payload
    assert calls == 2
    assert len(sleeps) == 1


def test_download_retries_connect_and_mid_stream_errors(
    sync_server: _SyncMockServer,
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setattr("sharelift.sync.time.sleep", lambda _s: None)

    drive_base = f"{sync_server.base_url}/_api/v2.0/drives/drv1"
    payload = b"complete-stream-data"
    sync_server.tree_children["root"] = [
        {
            "id": "stream-flaky",
            "name": "stream.bin",
            "size": len(payload),
            "@content.downloadUrl": f"{sync_server.base_url}/dl/stream",
        }
    ]
    client = SharePointV2Client(drive_base=drive_base, token="tok_stream", max_retries=3)

    attempt = 0

    class _StreamResp:
        def __init__(self, fail_mid_stream: bool) -> None:
            self.status_code = 200
            self.headers = {"Content-Length": str(len(payload))}
            self._fail = fail_mid_stream

        def raise_for_status(self) -> None:
            return

        def iter_content(self, chunk_size: int = 8192) -> Iterator[bytes]:
            if self._fail:
                yield b"partial-"
                raise requests.exceptions.ChunkedEncodingError("connection dropped")
            yield payload

        def close(self) -> None:
            return

        def __enter__(self) -> _StreamResp:
            return self

        def __exit__(self, *args: Any) -> None:
            self.close()

    real_get = client.session.get

    def _fake_get(url: str, **kwargs: Any) -> Any:
        if "/dl/" not in url:
            return real_get(url, **kwargs)
        nonlocal attempt
        attempt += 1
        if attempt == 1:
            raise requests.ConnectionError("dns blip")
        if attempt == 2:
            return _StreamResp(fail_mid_stream=True)
        return _StreamResp(fail_mid_stream=False)

    monkeypatch.setattr(client.session, "get", _fake_get)

    dest = tmp_path / "stream_dest"
    stats = sync_tree(client, str(dest))
    assert stats.transferred_files == 1
    assert stats.failed_files == 0
    assert (dest / "stream.bin").read_bytes() == payload
    assert attempt == 3
    assert list(dest.rglob("*.part")) == []


def test_download_does_not_retry_non_retryable_404(
    sync_server: _SyncMockServer,
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setattr("sharelift.sync.time.sleep", lambda _s: None)
    drive_base = f"{sync_server.base_url}/_api/v2.0/drives/drv1"
    sync_server.tree_children["root"] = [
        {
            "id": "missing",
            "name": "missing.bin",
            "size": 10,
            "@content.downloadUrl": f"{sync_server.base_url}/dl/missing",
        }
    ]
    sync_server.file_blobs["/dl/missing"] = (404, b"not found")

    client = SharePointV2Client(drive_base=drive_base, token="tok_404", max_retries=3)
    stats = sync_tree(client, str(tmp_path / "dest"))
    assert stats.failed_files == 1
    assert sync_server.download_hits.count("/dl/missing") == 1


def test_part_file_created_beside_destination_not_in_tmp(
    sync_server: _SyncMockServer,
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    drive_base = f"{sync_server.base_url}/_api/v2.0/drives/drv1"
    payload = b"same-dir-part-bytes"
    sync_server.tree_children["root"] = [
        {"id": "sub", "name": "nested", "folder": {"childCount": 1}},
    ]
    sync_server.tree_children["sub"] = [
        {
            "id": "p1",
            "name": "file.bin",
            "size": len(payload),
            "@content.downloadUrl": f"{sync_server.base_url}/dl/p1",
        }
    ]
    sync_server.file_blobs["/dl/p1"] = (200, payload)

    mkstemp_dirs: list[str | None] = []
    real_mkstemp = tempfile.mkstemp

    def _spy_mkstemp(*args: Any, **kwargs: Any) -> tuple[int, str]:
        mkstemp_dirs.append(kwargs.get("dir"))
        return real_mkstemp(*args, **kwargs)

    def _forbid_tmpdir(*args: Any, **kwargs: Any) -> Any:
        raise AssertionError("TemporaryDirectory should not be used")

    monkeypatch.setattr("sharelift.sync.tempfile.mkstemp", _spy_mkstemp)
    monkeypatch.setattr("sharelift.sync.tempfile.TemporaryDirectory", _forbid_tmpdir)

    dest = tmp_path / "out"
    client = SharePointV2Client(drive_base=drive_base, token="tok_part")
    stats = sync_tree(client, str(dest))

    assert stats.transferred_files == 1
    assert mkstemp_dirs == [str((dest / "nested").resolve())]
    assert list(dest.rglob("*.part")) == []


def test_dest_path_is_directory_fails_without_moving_inside(
    sync_server: _SyncMockServer,
    tmp_path: Path,
) -> None:
    drive_base = f"{sync_server.base_url}/_api/v2.0/drives/drv1"
    payload = b"should-not-land-inside-dir"
    sync_server.tree_children["root"] = [
        {
            "id": "dir-collision",
            "name": "collision",
            "size": len(payload),
            "@content.downloadUrl": f"{sync_server.base_url}/dl/col",
        }
    ]
    sync_server.file_blobs["/dl/col"] = (200, payload)

    dest = tmp_path / "out"
    collision_dir = dest / "collision"
    collision_dir.mkdir(parents=True)

    client = SharePointV2Client(drive_base=drive_base, token="tok_dir")
    stats = sync_tree(client, str(dest))

    assert stats.failed_files == 1
    assert stats.transferred_files == 0
    assert "directory" in stats.failures[0]["error"].lower()
    assert list(collision_dir.iterdir()) == []


def test_truncated_download_fails_retries_and_preserves_destination(
    sync_server: _SyncMockServer,
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setattr("sharelift.sync.time.sleep", lambda _s: None)
    drive_base = f"{sync_server.base_url}/_api/v2.0/drives/drv1"
    sync_server.tree_children["root"] = [
        {
            "id": "trunc",
            "name": "file.bin",
            "size": 20,
            "@content.downloadUrl": f"{sync_server.base_url}/dl/trunc",
        }
    ]

    dest = tmp_path / "out"
    dest.mkdir()
    existing = dest / "file.bin"
    existing.write_bytes(b"old")  # size 3 != 20, so sync attempts download

    client = SharePointV2Client(drive_base=drive_base, token="tok_trunc", max_retries=2)
    attempts = 0

    class _TruncResp:
        def __init__(self) -> None:
            self.status_code = 200
            self.headers = {"Content-Length": "20"}

        def raise_for_status(self) -> None:
            return

        def iter_content(self, chunk_size: int = 8192) -> Iterator[bytes]:
            yield b"12345"

        def close(self) -> None:
            return

        def __enter__(self) -> _TruncResp:
            return self

        def __exit__(self, *args: Any) -> None:
            self.close()

    real_get = client.session.get

    def _fake_get(url: str, **kwargs: Any) -> Any:
        if "/dl/" not in url:
            return real_get(url, **kwargs)
        nonlocal attempts
        attempts += 1
        return _TruncResp()

    monkeypatch.setattr(client.session, "get", _fake_get)

    stats = sync_tree(client, str(dest))
    assert stats.failed_files == 1
    assert stats.transferred_files == 0
    assert attempts == 3
    assert existing.read_bytes() == b"old"
    assert list(dest.rglob("*.part")) == []


def test_zero_byte_file_download_succeeds(
    sync_server: _SyncMockServer,
    tmp_path: Path,
) -> None:
    drive_base = f"{sync_server.base_url}/_api/v2.0/drives/drv1"
    sync_server.tree_children["root"] = [
        {
            "id": "empty",
            "name": "empty.txt",
            "size": 0,
            "@content.downloadUrl": f"{sync_server.base_url}/dl/empty",
        }
    ]
    sync_server.file_blobs["/dl/empty"] = (200, b"")

    dest = tmp_path / "zero_out"
    client = SharePointV2Client(drive_base=drive_base, token="tok_zero")
    stats = sync_tree(client, str(dest))

    assert stats.transferred_files == 1
    assert stats.failed_files == 0
    assert (dest / "empty.txt").read_bytes() == b""


def test_download_one_second_refresh_none_raises_runtime_error(
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    client = SharePointV2Client(
        drive_base="https://example.sharepoint.com/_api/v2.0/drives/drv1",
        token="tok_old",
        max_retries=0,
        token_refresher=lambda: "tok_fresh",
    )

    class _Resp401:
        status_code = 401
        headers: dict[str, str] = {}

        def close(self) -> None:
            return

        def __enter__(self) -> _Resp401:
            return self

        def __exit__(self, *args: Any) -> None:
            self.close()

    refresh_urls = iter(["https://cdn.example/dl-retry", None])
    monkeypatch.setattr(client, "get_download_url", lambda _item_id: next(refresh_urls))
    monkeypatch.setattr(client.session, "get", lambda *_a, **_kw: _Resp401())

    from sharelift.sync import _download_one

    with pytest.raises(RuntimeError, match="Failed to refresh @content.downloadUrl"):
        _download_one(
            client,
            {
                "id": "item-1",
                "rel_path": "doc.pdf",
                "size": 10,
                "download_url": "https://cdn.example/dl-initial",
            },
            tmp_path / "doc.pdf",
            chunk_size=8192,
        )


@pytest.mark.parametrize(
    "bad_path",
    [
        "",
        "/",
        "/etc/passwd",
        "\\windows\\system32",
        "a\\b.txt",
        "..",
        "../outside.txt",
        "a/../b.txt",
        "C:foo.txt",
        "C:/foo/bar.txt",
        "c:relative/file.txt",
    ],
)
def test_safe_dest_path_rejects_unsafe_inputs(tmp_path: Path, bad_path: str) -> None:
    with pytest.raises(ValueError):
        _safe_dest_path(tmp_path, bad_path)


def test_safe_dest_path_allows_normal_nested_paths(tmp_path: Path) -> None:
    resolved = _safe_dest_path(tmp_path, "a/b.dir/my file..v2.txt")
    assert resolved == (tmp_path / "a" / "b.dir" / "my file..v2.txt").resolve()


def test_matches_entry_is_case_sensitive() -> None:
    entry = {"rel_path": "docs/a.pdf", "size": 100, "is_onenote": False}
    assert _matches_entry(entry, ["*.pdf"], None, None, None, False) is True
    assert _matches_entry(entry, ["*.PDF"], None, None, None, False) is False
    assert _matches_entry(entry, None, ["*.PDF"], None, None, False) is True
    assert _matches_entry(entry, None, ["*.pdf"], None, None, False) is False


def test_stale_failed_manifest_cleared_on_success_and_kept_on_dry_run(
    sync_server: _SyncMockServer,
    tmp_path: Path,
) -> None:
    drive_base = f"{sync_server.base_url}/_api/v2.0/drives/drv1"
    payload = b"clean-success"
    sync_server.tree_children["root"] = [
        {
            "id": "ok1",
            "name": "ok.txt",
            "size": len(payload),
            "@content.downloadUrl": f"{sync_server.base_url}/dl/ok1",
        }
    ]
    sync_server.file_blobs["/dl/ok1"] = (200, payload)

    manifest = tmp_path / "reports" / "failed.json"
    manifest.parent.mkdir(parents=True)
    stale_content = json.dumps([{"id": "old", "rel_path": "old.txt", "error": "stale"}])
    manifest.write_text(stale_content, encoding="utf-8")

    client = SharePointV2Client(drive_base=drive_base, token="tok_manifest")
    dest = tmp_path / "out"

    # dry_run leaves existing manifest untouched
    sync_tree(client, str(dest), dry_run=True, failed_manifest=str(manifest))
    assert manifest.read_text(encoding="utf-8") == stale_content

    # successful non-dry-run clears stale manifest to []
    stats = sync_tree(client, str(dest), failed_manifest=str(manifest))
    assert stats.failed_files == 0
    assert json.loads(manifest.read_text(encoding="utf-8")) == []


def test_max_rate_zero_raises_value_error(
    sync_server: _SyncMockServer,
    tmp_path: Path,
) -> None:
    drive_base = f"{sync_server.base_url}/_api/v2.0/drives/drv1"
    sync_server.tree_children["root"] = []
    client = SharePointV2Client(drive_base=drive_base, token="tok_rate0")
    with pytest.raises(ValueError, match="max_rate"):
        sync_tree(client, str(tmp_path / "out"), max_rate=0)


def test_build_tree_and_sync_tree_validate_top_and_concurrency(
    sync_server: _SyncMockServer,
    tmp_path: Path,
) -> None:
    drive_base = f"{sync_server.base_url}/_api/v2.0/drives/drv1"
    sync_server.tree_children["root"] = []
    client = SharePointV2Client(drive_base=drive_base, token="tok_val")
    with pytest.raises(ValueError, match="top"):
        build_tree(client, top=-1)
    with pytest.raises(ValueError, match="concurrency"):
        sync_tree(client, str(tmp_path / "out"), concurrency=0)


def test_max_rate_scales_effective_chunk_size(
    sync_server: _SyncMockServer,
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setattr("sharelift.sync.time.sleep", lambda _s: None)
    drive_base = f"{sync_server.base_url}/_api/v2.0/drives/drv1"
    payload = b"X" * 1024
    sync_server.tree_children["root"] = [
        {
            "id": "cs1",
            "name": "scaled.bin",
            "size": len(payload),
            "@content.downloadUrl": f"{sync_server.base_url}/dl/cs1",
        }
    ]
    client = SharePointV2Client(drive_base=drive_base, token="tok_chunk")
    seen_chunk_sizes: list[int] = []

    class _ChunkSpyResp:
        status_code = 200
        headers = {"Content-Length": str(len(payload))}

        def raise_for_status(self) -> None:
            return

        def iter_content(self, chunk_size: int = 1) -> Iterator[bytes]:
            seen_chunk_sizes.append(chunk_size)
            yield payload

        def close(self) -> None:
            return

        def __enter__(self) -> _ChunkSpyResp:
            return self

        def __exit__(self, *args: Any) -> None:
            self.close()

    real_get = client.session.get

    def _spy_get(url: str, **kwargs: Any) -> Any:
        if "/dl/" not in url:
            return real_get(url, **kwargs)
        return _ChunkSpyResp()

    monkeypatch.setattr(client.session, "get", _spy_get)

    # max_rate=100_000 -> max(8192, 100_000 // 10) = 10_000 < default 4MB chunk_size
    stats = sync_tree(client, str(tmp_path / "out"), max_rate=100_000)
    assert stats.transferred_files == 1
    assert seen_chunk_sizes == [10_000]
