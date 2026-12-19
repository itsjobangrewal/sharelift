"""Tests for sharelift.cli."""

from __future__ import annotations

import base64
import hashlib
import io
import json
import threading
from collections.abc import Iterator
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any
from urllib.parse import urlparse

import pytest

from sharelift.cli import _interactive_token_refresher, _resolve_target, build_parser, main


def _make_jwt(exp: int) -> str:
    header = base64.urlsafe_b64encode(b'{"alg":"RS256"}').rstrip(b"=").decode("ascii")
    payload = (
        base64.urlsafe_b64encode(json.dumps({"exp": exp}).encode("utf-8"))
        .rstrip(b"=")
        .decode("ascii")
    )
    return f"{header}.{payload}.sig_secret_tail_9999"


class _CliMockServer:
    def __init__(self) -> None:
        self.tree: dict[str, list[dict[str, Any]]] = {}
        self.item_refresh: dict[str, str] = {}
        self.file_blobs: dict[str, bytes] = {}
        server_ref = self

        class Handler(BaseHTTPRequestHandler):
            def do_GET(self) -> None:  # noqa: N802
                path = urlparse(self.path).path
                if path in server_ref.file_blobs:
                    blob = server_ref.file_blobs[path]
                    self.send_response(200)
                    self.send_header("Content-Length", str(len(blob)))
                    self.end_headers()
                    self.wfile.write(blob)
                    return
                if path.endswith("/root/children"):
                    body = {"value": server_ref.tree.get("root", [])}
                    payload = json.dumps(body).encode("utf-8")
                    self.send_response(200)
                    self.send_header("Content-Type", "application/json")
                    self.send_header("Content-Length", str(len(payload)))
                    self.end_headers()
                    self.wfile.write(payload)
                    return
                if "/items/" in path and path.endswith("/children"):
                    item_id = path.split("/items/")[1].split("/children")[0]
                    body = {"value": server_ref.tree.get(item_id, [])}
                    payload = json.dumps(body).encode("utf-8")
                    self.send_response(200)
                    self.send_header("Content-Type", "application/json")
                    self.send_header("Content-Length", str(len(payload)))
                    self.end_headers()
                    self.wfile.write(payload)
                    return
                if "/items/" in path:
                    item_id = path.split("/items/")[1]
                    dl = server_ref.item_refresh.get(item_id)
                    if dl:
                        payload = json.dumps(
                            {"id": item_id, "@content.downloadUrl": dl}
                        ).encode("utf-8")
                        self.send_response(200)
                        self.send_header("Content-Type", "application/json")
                        self.send_header("Content-Length", str(len(payload)))
                        self.end_headers()
                        self.wfile.write(payload)
                        return
                self.send_response(404)
                self.end_headers()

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
def cli_server() -> Iterator[_CliMockServer]:
    srv = _CliMockServer()
    try:
        yield srv
    finally:
        srv.close()


def test_cli_parse_curl_json_and_text_redact_token(
    capsys: pytest.CaptureFixture[str],
) -> None:
    raw_token = _make_jwt(1893456000)
    curl_cmd = (
        "curl 'https://contoso.sharepoint.com/_api/v2.0/drives/drv-cli"
        f"/items/folder1/children?access_token={raw_token}'"
    )

    rc = main(["parse-curl", "--input", curl_cmd, "--json"])
    assert rc == 0
    captured = capsys.readouterr()
    assert raw_token not in captured.out
    assert raw_token not in captured.err

    data = json.loads(captured.out)
    assert data["drive_base"] == "https://contoso.sharepoint.com/_api/v2.0/drives/drv-cli"
    assert data["item_id"] == "folder1"
    assert data["token"] == f"{raw_token[:4]}...{raw_token[-4:]}"
    assert data["expires_at"] == 1893456000

    rc_text = main(["parse-curl", "--input", curl_cmd])
    assert rc_text == 0
    captured_text = capsys.readouterr()
    assert raw_token not in captured_text.out
    assert f"{raw_token[:4]}...{raw_token[-4:]}" in captured_text.out


def test_cli_inspect_json(
    cli_server: _CliMockServer,
    capsys: pytest.CaptureFixture[str],
) -> None:
    raw_token = _make_jwt(1893456000)
    cli_server.tree["root"] = [
        {"id": "d1", "name": "photos", "folder": {"childCount": 0}},
        {"id": "f1", "name": "a.txt", "size": 1024, "@content.downloadUrl": "https://cdn/a"},
    ]
    drive_url = f"{cli_server.base_url}/_api/v2.0/drives/drv-inspect"

    rc = main(["inspect", "--drive-url", drive_url, "--token", raw_token, "--json"])
    assert rc == 0

    captured = capsys.readouterr()
    assert raw_token not in captured.out
    assert raw_token not in captured.err

    payload = json.loads(captured.out)
    assert payload["drive_base"] == drive_url
    assert payload["root_id"] == "root"
    assert payload["file_count"] == 1
    assert payload["folder_count"] == 1
    assert payload["total_bytes"] == 1024


def test_cli_sync_dry_run_redacts_token_and_writes_no_files(
    cli_server: _CliMockServer,
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
) -> None:
    raw_token = _make_jwt(1893456000)
    cli_server.tree["root"] = [
        {"id": "f1", "name": "hello.txt", "size": 512, "@content.downloadUrl": "https://cdn/h"},
    ]
    curl_url = (
        f"{cli_server.base_url}/_api/v2.0/drives/drv-sync/root/children"
        f"?access_token={raw_token}"
    )
    dest = tmp_path / "sync_out"

    rc = main(["sync", "--dest", str(dest), "--curl", curl_url, "--dry-run"])
    assert rc == 0

    captured = capsys.readouterr()
    assert raw_token not in captured.out
    assert raw_token not in captured.err
    assert "[dry_run] hello.txt" in captured.out
    assert "Dry run complete:" in captured.out
    assert not dest.exists()


def test_cli_inspect_include_exclude_and_sync_verify_hash_quiet(
    cli_server: _CliMockServer,
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
) -> None:
    raw_token = _make_jwt(1893456000)
    data = b"cli-verified-bytes"
    sha256_hex = hashlib.sha256(data).hexdigest()

    cli_server.tree["root"] = [
        {
            "id": "f1",
            "name": "keep.txt",
            "size": len(data),
            "@content.downloadUrl": f"{cli_server.base_url}/dl/f1",
            "file": {"hashes": {"sha256Hash": sha256_hex}},
        },
        {
            "id": "f2",
            "name": "ignore.txt",
            "size": 100,
            "@content.downloadUrl": f"{cli_server.base_url}/dl/f2",
        },
    ]
    cli_server.file_blobs["/dl/f1"] = data
    drive_url = f"{cli_server.base_url}/_api/v2.0/drives/drv-filt"

    rc_ins = main(
        [
            "inspect",
            "--drive-url",
            drive_url,
            "--token",
            raw_token,
            "--include",
            "*.txt",
            "--exclude",
            "ignore*",
            "--json",
        ]
    )
    assert rc_ins == 0
    ins_out = capsys.readouterr().out
    assert raw_token not in ins_out
    assert json.loads(ins_out)["file_count"] == 1

    dest = tmp_path / "quiet_out"
    rc_sync = main(
        [
            "sync",
            "--dest",
            str(dest),
            "--drive-url",
            drive_url,
            "--token",
            raw_token,
            "--include",
            "*.txt",
            "--exclude",
            "ignore*",
            "--verify-hash",
            "--quiet",
        ]
    )
    assert rc_sync == 0
    sync_out = capsys.readouterr().out
    assert raw_token not in sync_out
    assert "[transferred]" not in sync_out
    assert "Sync complete: 1 transferred" in sync_out
    assert (dest / "keep.txt").read_bytes() == data
    assert not (dest / "ignore.txt").exists()


def test_cli_retry_subcommand(
    cli_server: _CliMockServer,
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
) -> None:
    raw_token = _make_jwt(1893456000)
    payload = b"retry-cli-payload"
    sha256_hex = hashlib.sha256(payload).hexdigest()

    cli_server.item_refresh["r1"] = f"{cli_server.base_url}/dl/r1"
    cli_server.file_blobs["/dl/r1"] = payload

    manifest = tmp_path / "failed.json"
    manifest.write_text(
        json.dumps(
            [
                {
                    "id": "r1",
                    "rel_path": "sub/retried.bin",
                    "size": len(payload),
                    "hashes": {"sha256Hash": sha256_hex},
                }
            ]
        ),
        encoding="utf-8",
    )

    dest = tmp_path / "retry_cli_out"
    drive_url = f"{cli_server.base_url}/_api/v2.0/drives/drv-retry"
    rc = main(
        [
            "retry",
            "--failed-manifest",
            str(manifest),
            "--dest",
            str(dest),
            "--drive-url",
            drive_url,
            "--token",
            raw_token,
            "--verify-hash",
        ]
    )
    assert rc == 0
    captured = capsys.readouterr()
    assert raw_token not in captured.out
    assert raw_token not in captured.err
    assert "Retry complete: 1 transferred, 0 skipped, 0 failed" in captured.out
    assert (dest / "sub" / "retried.bin").read_bytes() == payload


def test_cli_tree_json_and_ascii(
    cli_server: _CliMockServer,
    capsys: pytest.CaptureFixture[str],
) -> None:
    raw_token = _make_jwt(1893456000)
    cli_server.tree["root"] = [
        {"id": "d1", "name": "videos", "folder": {"childCount": 1}},
        {"id": "f0", "name": "note.one", "size": 9999, "package": {"type": "oneNote"}},
    ]
    cli_server.tree["d1"] = [
        {"id": "f1", "name": "clip.mp4", "size": 2048},
    ]
    drive_url = f"{cli_server.base_url}/_api/v2.0/drives/drv-tree"

    rc_json = main(
        [
            "tree",
            "--drive-url",
            drive_url,
            "--token",
            raw_token,
            "--depth",
            "2",
            "--top",
            "5",
            "--skip-onenote",
            "--json",
        ]
    )
    assert rc_json == 0
    out_json = capsys.readouterr().out
    assert raw_token not in out_json
    parsed = json.loads(out_json)
    assert parsed["total_files"] == 1
    assert parsed["folders"][0]["path"] == "videos"
    assert parsed["folders"][0]["total_bytes"] == 2048

    rc_ascii = main(
        [
            "tree",
            "--drive-url",
            drive_url,
            "--token",
            raw_token,
            "--skip-onenote",
        ]
    )
    assert rc_ascii == 0
    out_ascii = capsys.readouterr().out
    assert raw_token not in out_ascii
    assert "videos" in out_ascii


def test_cli_size_onenote_max_rate_and_proxy_flags(
    cli_server: _CliMockServer,
    tmp_path: Path,
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
) -> None:
    raw_token = _make_jwt(1893456000)
    data = b"Z" * 512
    cli_server.tree["root"] = [
        {
            "id": "small",
            "name": "small.txt",
            "size": 10,
            "@content.downloadUrl": f"{cli_server.base_url}/dl/small",
        },
        {
            "id": "target",
            "name": "target.bin",
            "size": len(data),
            "@content.downloadUrl": f"{cli_server.base_url}/dl/target",
        },
        {
            "id": "nb",
            "name": "Notes.one",
            "size": 500,
            "package": {"type": "oneNote"},
        },
    ]
    cli_server.file_blobs["/dl/target"] = data
    drive_url = f"{cli_server.base_url}/_api/v2.0/drives/drv-flags"

    from sharelift.client import SharePointV2Client

    captured_proxies: list[dict[str, str]] = []
    orig_init = SharePointV2Client.__init__

    def _wrapped_init(self: Any, *args: Any, **kwargs: Any) -> None:
        orig_init(self, *args, **kwargs)
        captured_proxies.append(dict(self.session.proxies))
        # Clear proxies so request hits local mock server directly
        self.session.proxies = {}

    monkeypatch.setattr("sharelift.cli.SharePointV2Client.__init__", _wrapped_init)

    dest = tmp_path / "flags_out"
    rc = main(
        [
            "sync",
            "--dest",
            str(dest),
            "--drive-url",
            drive_url,
            "--token",
            raw_token,
            "--min-size",
            "100B",
            "--max-size",
            "1K",
            "--skip-onenote",
            "--max-rate",
            "10M",
            "--proxy",
            "http://127.0.0.1:9999",
            "--quiet",
        ]
    )
    assert rc == 0
    out = capsys.readouterr().out
    assert raw_token not in out
    assert captured_proxies == [{"http": "http://127.0.0.1:9999", "https": "http://127.0.0.1:9999"}]
    assert (dest / "target.bin").read_bytes() == data
    assert not (dest / "small.txt").exists()
    assert not (dest / "Notes.one").exists()


def test_resolve_target_env_token_and_override(monkeypatch: pytest.MonkeyPatch) -> None:
    parser = build_parser()
    drive_url = "https://contoso.sharepoint.com/_api/v2.0/drives/drv-env"

    monkeypatch.setenv("SHARELIFT_TOKEN", "tok_from_env")
    args_env = parser.parse_args(["inspect", "--drive-url", drive_url])
    assert _resolve_target(args_env) == (drive_url, "tok_from_env", "root")

    args_override = parser.parse_args(
        ["inspect", "--drive-url", drive_url, "--token", "tok_explicit"]
    )
    assert _resolve_target(args_override) == (drive_url, "tok_explicit", "root")

    monkeypatch.delenv("SHARELIFT_TOKEN", raising=False)
    args_missing = parser.parse_args(["inspect", "--drive-url", drive_url])
    with pytest.raises(ValueError, match="SHARELIFT_TOKEN"):
        _resolve_target(args_missing)


def test_interactive_token_refresher_requires_tty(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    class _NonTtyStdin(io.StringIO):
        def isatty(self) -> bool:
            return False

    monkeypatch.setattr("sharelift.cli.sys.stdin", _NonTtyStdin("not-a-tty\n"))
    with pytest.raises(ValueError, match="interactive terminal"):
        _interactive_token_refresher()


def test_version_export_flag_and_module_entrypoint(
    capsys: pytest.CaptureFixture[str],
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    import runpy

    import sharelift

    assert "__version__" in sharelift.__all__
    assert isinstance(sharelift.__version__, str) and sharelift.__version__

    with pytest.raises(SystemExit) as exc_flag:
        main(["--version"])
    assert exc_flag.value.code == 0
    assert f"sharelift {sharelift.__version__}" in capsys.readouterr().out

    monkeypatch.setattr("sys.argv", ["sharelift", "--version"])
    with pytest.raises(SystemExit) as exc_mod:
        runpy.run_module("sharelift", run_name="__main__")
    assert exc_mod.value.code == 0
    assert f"sharelift {sharelift.__version__}" in capsys.readouterr().out


def test_cli_validation_timeout_concurrency_and_top() -> None:
    parser = build_parser()
    drive_url = "https://contoso.sharepoint.com/_api/v2.0/drives/drv1"

    parsed = parser.parse_args(
        ["sync", "--dest", "/tmp/out", "--drive-url", drive_url, "--timeout", "12.5"]
    )
    assert parsed.timeout == 12.5

    with pytest.raises(SystemExit):
        parser.parse_args(
            ["inspect", "--drive-url", drive_url, "--timeout", "0"]
        )
    with pytest.raises(SystemExit):
        parser.parse_args(
            ["inspect", "--drive-url", drive_url, "--timeout", "-5"]
        )
    with pytest.raises(SystemExit):
        parser.parse_args(
            ["sync", "--dest", "/tmp/out", "--drive-url", drive_url, "--concurrency", "0"]
        )
    with pytest.raises(SystemExit):
        parser.parse_args(["tree", "--drive-url", drive_url, "--top", "-1"])
    assert parser.parse_args(["tree", "--drive-url", drive_url, "--top", "0"]).top == 0


def test_cli_keyboard_interrupt_returns_130(
    monkeypatch: pytest.MonkeyPatch,
    capsys: pytest.CaptureFixture[str],
) -> None:
    def _raise_kbi(_args: Any) -> int:
        raise KeyboardInterrupt

    monkeypatch.setattr("sharelift.cli._cmd_parse_curl", _raise_kbi)
    rc = main(["parse-curl", "--input", "https://example.com"])
    assert rc == 130
    assert "Interrupted" in capsys.readouterr().err


def test_cli_parse_curl_aliases_and_http_warning(
    tmp_path: Path,
    capsys: pytest.CaptureFixture[str],
) -> None:
    raw_token = _make_jwt(1893456000)
    curl_cmd = (
        "curl 'https://contoso.sharepoint.com/_api/v2.0/drives/drv-alias"
        f"/root/children?access_token={raw_token}'"
    )
    assert main(["parse-curl", "--curl", curl_cmd, "--json"]) == 0
    assert json.loads(capsys.readouterr().out)["drive_base"].endswith("/drv-alias")

    curl_file = tmp_path / "cmd.curl"
    curl_file.write_text(curl_cmd, encoding="utf-8")
    assert main(["parse-curl", "--curl-file", str(curl_file), "--json"]) == 0
    assert json.loads(capsys.readouterr().out)["drive_base"].endswith("/drv-alias")

    parser = build_parser()
    insecure_args = parser.parse_args(
        [
            "inspect",
            "--drive-url",
            "http://sharepoint.example.com/_api/v2.0/drives/drv-http",
            "--token",
            "tok_http",
        ]
    )
    _resolve_target(insecure_args)
    assert "insecure http://" in capsys.readouterr().err

    local_args = parser.parse_args(
        [
            "inspect",
            "--drive-url",
            "http://127.0.0.1:8080/_api/v2.0/drives/drv-local",
            "--token",
            "tok_local",
        ]
    )
    _resolve_target(local_args)
    assert capsys.readouterr().err == ""
