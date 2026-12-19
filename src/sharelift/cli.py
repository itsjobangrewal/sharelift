"""Command-line interface for sharelift."""

from __future__ import annotations

import argparse
import getpass
import json
import os
import sys
import time
from collections.abc import Callable
from datetime import datetime, timezone
from pathlib import Path
from typing import Any
from urllib.parse import urlparse

from sharelift import __version__
from sharelift.client import SharePointV2Client
from sharelift.curl_parser import CurlTarget, parse_curl_or_url, redact_token, sanitize_text
from sharelift.sync import (
    SyncStats,
    build_tree,
    inspect_tree,
    parse_size,
    retry_failed,
    sync_tree,
)

_sanitize_text = sanitize_text


def _format_expiry(expires_at: int | None) -> tuple[bool | None, str]:
    """Return (is_expired, human_status) for an optional Unix timestamp."""
    if expires_at is None:
        return None, "unknown"
    dt = datetime.fromtimestamp(expires_at, tz=timezone.utc).strftime("%Y-%m-%d %H:%M:%S UTC")
    now = int(time.time())
    if expires_at <= now:
        return True, f"expired ({dt})"
    remaining = expires_at - now
    return False, f"valid (expires {dt}, in {remaining}s)"


def _read_text_input(inline: str | None, file_path: str | None, *, label: str) -> str:
    """Read input from an inline string, a file path, or stdin."""
    if inline is not None:
        return inline
    if file_path is not None:
        return Path(file_path).read_text(encoding="utf-8")
    if not sys.stdin.isatty():
        data = sys.stdin.read()
        if data.strip():
            return data
    raise ValueError(f"Provide {label} via inline flag, file flag, or stdin.")


def _warn_if_insecure_url(drive_base: str) -> None:
    """Print a warning to stderr when using plaintext HTTP for a non-localhost host."""
    parsed = urlparse(drive_base)
    host = (parsed.hostname or "").lower()
    if parsed.scheme.lower() == "http" and host not in ("localhost", "127.0.0.1", "::1"):
        print(
            f"warning: insecure http:// URL for host {host!r}; "
            "access token will be sent unencrypted.",
            file=sys.stderr,
        )


def _positive_float(value: str) -> float:
    """Argparse type validator for strictly positive floats."""
    try:
        parsed = float(value)
    except ValueError as exc:
        raise argparse.ArgumentTypeError(f"invalid float value: {value!r}") from exc
    if parsed <= 0:
        raise argparse.ArgumentTypeError(f"value must be > 0 (got {value!r})")
    return parsed


def _positive_int(value: str) -> int:
    """Argparse type validator for integers >= 1."""
    try:
        parsed = int(value)
    except ValueError as exc:
        raise argparse.ArgumentTypeError(f"invalid integer value: {value!r}") from exc
    if parsed < 1:
        raise argparse.ArgumentTypeError(f"value must be >= 1 (got {value!r})")
    return parsed


def _non_negative_int(value: str) -> int:
    """Argparse type validator for integers >= 0."""
    try:
        parsed = int(value)
    except ValueError as exc:
        raise argparse.ArgumentTypeError(f"invalid integer value: {value!r}") from exc
    if parsed < 0:
        raise argparse.ArgumentTypeError(f"value must be >= 0 (got {value!r})")
    return parsed


def _resolve_target(args: argparse.Namespace) -> tuple[str, str, str]:
    """Resolve (drive_base, token, root_item_id) from CLI arguments."""
    has_curl = (
        getattr(args, "curl", None) is not None
        or getattr(args, "curl_file", None) is not None
    )
    has_direct = (
        getattr(args, "drive_url", None) is not None
        or getattr(args, "token", None) is not None
    )

    if has_curl and has_direct:
        raise ValueError("Use either --curl/--curl-file or --drive-url/--token, not both.")

    if has_direct:
        token = args.token if args.token is not None else os.environ.get("SHARELIFT_TOKEN")
        if not args.drive_url or not token:
            raise ValueError(
                "Both --drive-url and --token (or SHARELIFT_TOKEN env var) "
                "are required when specifying a drive directly."
            )
        drive_base = args.drive_url.rstrip("/")
        _warn_if_insecure_url(drive_base)
        root_id = args.root_id or "root"
        return drive_base, token, root_id

    if has_curl:
        raw = _read_text_input(args.curl, args.curl_file, label="--curl or --curl-file")
        target: CurlTarget = parse_curl_or_url(raw)
        _warn_if_insecure_url(target.drive_base)
        root_id = args.root_id or target.item_id
        return target.drive_base, target.token, root_id

    if not sys.stdin.isatty():
        raw = sys.stdin.read()
        if raw.strip():
            target = parse_curl_or_url(raw)
            _warn_if_insecure_url(target.drive_base)
            root_id = args.root_id or target.item_id
            return target.drive_base, target.token, root_id

    raise ValueError(
        "Provide --curl, --curl-file, or --drive-url with --token (or SHARELIFT_TOKEN env var)."
    )


def _add_auth_args(parser: argparse.ArgumentParser) -> None:
    """Add shared SharePoint target/auth arguments to inspect and sync subparsers."""
    curl_group = parser.add_mutually_exclusive_group()
    curl_group.add_argument("--curl", help="Pasted SharePoint _api/v2.0 cURL command or URL.")
    curl_group.add_argument(
        "--curl-file",
        help="Path to a file containing the cURL command or URL.",
    )
    parser.add_argument("--drive-url", help="SharePoint _api/v2.0/drives/<driveId> base URL.")
    parser.add_argument(
        "--token",
        help="SharePoint access_token (used with --drive-url; falls back to SHARELIFT_TOKEN).",
    )
    parser.add_argument(
        "--root-id",
        default=None,
        help="Override root item ID (defaults to cURL item or 'root').",
    )


def _cmd_parse_curl(args: argparse.Namespace) -> int:
    raw = _read_text_input(args.input, args.file, label="--input or --file")
    target = parse_curl_or_url(raw)
    expired, expiry_status = _format_expiry(target.expires_at)
    redacted = redact_token(target.token)

    if args.json:
        payload = {
            "drive_base": target.drive_base,
            "item_id": target.item_id,
            "token": redacted,
            "expires_at": target.expires_at,
            "expired": expired,
            "expiry_status": expiry_status,
        }
        print(json.dumps(payload, indent=2))
    else:
        print(f"drive_base: {target.drive_base}")
        print(f"item_id:    {target.item_id}")
        print(f"token:      {redacted}")
        print(f"expiry:     {expiry_status}")
    return 0


def _add_filter_args(parser: argparse.ArgumentParser) -> None:
    """Add repeatable --include/--exclude globs, size filters, and --skip-onenote."""
    parser.add_argument(
        "--include",
        action="append",
        default=None,
        metavar="GLOB",
        help="Include only relative paths matching GLOB (repeatable).",
    )
    parser.add_argument(
        "--exclude",
        action="append",
        default=None,
        metavar="GLOB",
        help="Exclude relative paths matching GLOB (repeatable; wins over --include).",
    )
    parser.add_argument(
        "--min-size",
        default=None,
        metavar="SIZE",
        help="Minimum file size (e.g. 10MB, 512KB).",
    )
    parser.add_argument(
        "--max-size",
        default=None,
        metavar="SIZE",
        help="Maximum file size (e.g. 2GB, 500MB).",
    )
    parser.add_argument(
        "--skip-onenote",
        action="store_true",
        help="Skip OneNote notebooks/files (.one, .onetoc2, or oneNote package).",
    )


def _add_timeout_arg(parser: argparse.ArgumentParser) -> None:
    """Add --timeout argument."""
    parser.add_argument(
        "--timeout",
        type=_positive_float,
        default=60.0,
        metavar="SECONDS",
        help="HTTP request timeout in seconds (default: 60).",
    )


def _add_proxy_arg(parser: argparse.ArgumentParser) -> None:
    """Add --proxy argument."""
    parser.add_argument(
        "--proxy",
        default=None,
        metavar="URL",
        help="HTTP/HTTPS proxy URL (e.g. http://127.0.0.1:8080).",
    )


def _interactive_token_refresher() -> str:
    """Prompt on stderr/terminal for a fresh cURL, URL, or raw access token."""
    if not sys.stdin.isatty():
        raise ValueError(
            "--interactive-refresh requires an interactive terminal (TTY) on stdin."
        )
    print(
        "\n[sharelift] Access token expired (401). Paste a fresh cURL, URL, or token: ",
        end="",
        file=sys.stderr,
        flush=True,
    )
    raw = getpass.getpass("").strip()
    if not raw:
        raise ValueError("No token or cURL provided during interactive refresh.")
    if "_api/v2.0" in raw.lower() or raw.lower().startswith(("curl ", "http://", "https://")):
        return parse_curl_or_url(raw).token
    return raw


def _parse_optional_size(spec: str | None) -> int | None:
    """Parse an optional human-readable size string into bytes."""
    if spec is None:
        return None
    return parse_size(spec)


def _make_progress_cb(token: str | Callable[[], str], quiet: bool):
    """Build a progress callback that prints live GB, MB/s, and ETA unless quiet."""
    if quiet:
        return None

    def _on_progress(event: dict[str, Any] | str, *cb_args: Any, **cb_kwargs: Any) -> None:
        if isinstance(event, dict):
            status = event.get("status", "")
            rel_path = event.get("rel_path", "")
            if not rel_path:
                return
            line = f"[{status}] {rel_path}" if status else str(rel_path)
            if "transferred_bytes" in event and "total_bytes" in event:
                tx_gb = float(event["transferred_bytes"]) / (1024**3)
                tot_gb = float(event["total_bytes"]) / (1024**3)
                mb_s = float(event.get("mb_per_sec", 0.0))
                eta = float(event.get("eta_seconds", 0.0))
                line = f"{line} | {tx_gb:.3f}/{tot_gb:.3f} GB | {mb_s:.2f} MB/s | ETA {eta:.1f}s"
            if "error" in event:
                current_token = token() if callable(token) else token
                line = f"{line}: {_sanitize_text(str(event['error']), current_token)}"
            print(line)
        elif cb_kwargs:
            status = cb_kwargs.get("status", "")
            rel_path = cb_kwargs.get("rel_path", "")
            if rel_path:
                print(f"[{status}] {rel_path}" if status else str(rel_path))
        elif cb_args:
            print(f"[{event}] {cb_args[0]}")
        else:
            print(str(event))

    return _on_progress


def _print_sync_summary(mode: str, stats: SyncStats) -> None:
    """Print final sync or retry summary line."""
    print(
        f"{mode}: {stats.transferred_files} transferred, "
        f"{stats.skipped_files} skipped, "
        f"{stats.failed_files} failed "
        f"(total {stats.total_files} files, {stats.transferred_bytes} bytes "
        f"in {stats.elapsed_seconds:.2f}s)"
    )


def _cmd_inspect(args: argparse.Namespace) -> int:
    drive_base, token, root_id = _resolve_target(args)
    min_size = _parse_optional_size(args.min_size)
    max_size = _parse_optional_size(args.max_size)
    with SharePointV2Client(
        drive_base,
        token,
        timeout=args.timeout,
        proxy=args.proxy,
    ) as client:
        try:
            info: dict[str, Any] = inspect_tree(
                client,
                root_item_id=root_id,
                include=args.include,
                exclude=args.exclude,
                min_size=min_size,
                max_size=max_size,
                skip_onenote=args.skip_onenote,
            )
        except Exception as exc:
            raise RuntimeError(_sanitize_text(str(exc), token)) from exc

    file_count = int(info.get("file_count", info.get("files", 0)))
    folder_count = int(info.get("folder_count", info.get("folders", 0)))
    total_bytes = int(info.get("total_bytes", info.get("bytes", 0)))
    total_gb = float(info.get("total_gb", total_bytes / (1024**3)))

    if args.json:
        payload = {
            "drive_base": drive_base,
            "root_id": root_id,
            "file_count": file_count,
            "folder_count": folder_count,
            "total_bytes": total_bytes,
            "total_gb": round(total_gb, 4),
        }
        print(json.dumps(payload, indent=2))
    else:
        print(f"drive_base:   {drive_base}")
        print(f"root_id:      {root_id}")
        print(f"files:        {file_count}")
        print(f"folders:      {folder_count}")
        print(f"total_size:   {total_gb:.4f} GB ({total_bytes} bytes)")
    return 0


def _format_tree_table(tree_data: dict[str, Any]) -> str:
    """Render build_tree() output as an ASCII folder size table."""
    folders = tree_data.get("folders", [])
    total_files = int(tree_data.get("total_files", 0))
    total_bytes = int(tree_data.get("total_bytes", 0))
    total_gb = float(tree_data.get("total_gb", 0.0))

    if not folders:
        return (
            f"No matching files found.\n"
            f"Total: {total_files} files, {total_gb:.4f} GB ({total_bytes} bytes)"
        )

    path_width = max(len("Folder"), *(len(str(f["path"])) for f in folders))
    path_width = min(path_width, 60)
    header = f"{'Folder':<{path_width}} | {'Files':>7} | {'Size (GB)':>10} | {'Bytes':>14}"
    sep = "-" * len(header)
    lines = [header, sep]
    for folder in folders:
        path = str(folder["path"])
        if len(path) > path_width:
            path = "..." + path[-(path_width - 3) :]
        files_n = int(folder["file_count"])
        gb_val = float(folder["total_gb"])
        bytes_val = int(folder["total_bytes"])
        lines.append(f"{path:<{path_width}} | {files_n:>7} | {gb_val:>10.4f} | {bytes_val:>14}")
    lines.append(sep)
    lines.append(f"Total: {total_files} files, {total_gb:.4f} GB ({total_bytes} bytes)")
    return "\n".join(lines)


def _cmd_tree(args: argparse.Namespace) -> int:
    drive_base, token, root_id = _resolve_target(args)
    min_size = _parse_optional_size(args.min_size)
    max_size = _parse_optional_size(args.max_size)
    with SharePointV2Client(
        drive_base,
        token,
        timeout=args.timeout,
        proxy=args.proxy,
    ) as client:
        try:
            tree_data: dict[str, Any] = build_tree(
                client,
                root_item_id=root_id,
                include=args.include,
                exclude=args.exclude,
                min_size=min_size,
                max_size=max_size,
                skip_onenote=args.skip_onenote,
                depth=args.depth,
                top=args.top,
            )
        except Exception as exc:
            raise RuntimeError(_sanitize_text(str(exc), token)) from exc

    if args.json:
        print(json.dumps(tree_data, indent=2))
    else:
        print(_format_tree_table(tree_data))
    return 0


def _cmd_sync(args: argparse.Namespace) -> int:
    drive_base, token, root_id = _resolve_target(args)
    min_size = _parse_optional_size(args.min_size)
    max_size = _parse_optional_size(args.max_size)
    max_rate = _parse_optional_size(args.max_rate)
    refresher = _interactive_token_refresher if args.interactive_refresh else None
    with SharePointV2Client(
        drive_base,
        token,
        timeout=args.timeout,
        pool_size=max(16, args.concurrency),
        proxy=args.proxy,
        token_refresher=refresher,
    ) as client:
        progress_cb = _make_progress_cb(client.get_token, args.quiet)

        try:
            stats: SyncStats = sync_tree(
                client,
                dest_dir=args.dest,
                root_item_id=root_id,
                concurrency=args.concurrency,
                dry_run=args.dry_run,
                failed_manifest=args.failed_manifest,
                progress_cb=progress_cb,
                include=args.include,
                exclude=args.exclude,
                verify_hash=args.verify_hash,
                min_size=min_size,
                max_size=max_size,
                skip_onenote=args.skip_onenote,
                max_rate=max_rate,
            )
        except Exception as exc:
            raise RuntimeError(_sanitize_text(str(exc), client.get_token())) from exc

    mode = "Dry run complete" if args.dry_run else "Sync complete"
    _print_sync_summary(mode, stats)
    return 1 if stats.failed_files > 0 else 0


def _cmd_retry(args: argparse.Namespace) -> int:
    drive_base, token, _root_id = _resolve_target(args)
    max_rate = _parse_optional_size(args.max_rate)
    refresher = _interactive_token_refresher if args.interactive_refresh else None
    with SharePointV2Client(
        drive_base,
        token,
        timeout=args.timeout,
        pool_size=max(16, args.concurrency),
        proxy=args.proxy,
        token_refresher=refresher,
    ) as client:
        progress_cb = _make_progress_cb(client.get_token, args.quiet)

        try:
            stats: SyncStats = retry_failed(
                client,
                failed_manifest_path=args.failed_manifest,
                dest_dir=args.dest,
                concurrency=args.concurrency,
                verify_hash=args.verify_hash,
                max_rate=max_rate,
                failed_manifest=args.out_manifest,
                progress_cb=progress_cb,
            )
        except Exception as exc:
            raise RuntimeError(_sanitize_text(str(exc), client.get_token())) from exc

    _print_sync_summary("Retry complete", stats)
    return 1 if stats.failed_files > 0 else 0


def build_parser() -> argparse.ArgumentParser:
    """Construct the top-level ArgumentParser for sharelift."""
    parser = argparse.ArgumentParser(
        prog="sharelift",
        description="Lift files out of OAuth-locked SharePoint / OneDrive for Business.",
    )
    parser.add_argument(
        "--version",
        action="version",
        version=f"%(prog)s {__version__}",
    )
    subparsers = parser.add_subparsers(dest="command", required=True)

    p_parse = subparsers.add_parser(
        "parse-curl",
        help="Parse a SharePoint _api/v2.0 cURL command or URL and inspect token expiry.",
    )
    parse_group = p_parse.add_mutually_exclusive_group()
    parse_group.add_argument("--input", "--curl", dest="input", help="Inline cURL command or URL.")
    parse_group.add_argument(
        "--file",
        "--curl-file",
        dest="file",
        help="Path to a file containing the cURL command or URL.",
    )
    p_parse.add_argument("--json", action="store_true", help="Output result as JSON.")
    p_parse.set_defaults(func=_cmd_parse_curl)

    p_inspect = subparsers.add_parser(
        "inspect",
        help="Walk a SharePoint folder tree and report file/folder counts and total GB.",
    )
    _add_auth_args(p_inspect)
    _add_filter_args(p_inspect)
    _add_proxy_arg(p_inspect)
    _add_timeout_arg(p_inspect)
    p_inspect.add_argument("--json", action="store_true", help="Output result as JSON.")
    p_inspect.set_defaults(func=_cmd_inspect)

    p_tree = subparsers.add_parser(
        "tree",
        help="Summarize folder sizes up to a given depth as an ASCII table or JSON.",
    )
    _add_auth_args(p_tree)
    _add_filter_args(p_tree)
    _add_proxy_arg(p_tree)
    _add_timeout_arg(p_tree)
    p_tree.add_argument(
        "--depth",
        type=int,
        default=2,
        help="Folder depth to aggregate (default: 2).",
    )
    p_tree.add_argument(
        "--top",
        type=_non_negative_int,
        default=15,
        help="Max folders to show (0 for all, default: 15).",
    )
    p_tree.add_argument("--json", action="store_true", help="Output result as JSON.")
    p_tree.set_defaults(func=_cmd_tree)

    p_sync = subparsers.add_parser(
        "sync",
        help="Concurrently sync a SharePoint folder tree to a local directory.",
    )
    p_sync.add_argument("--dest", required=True, help="Destination directory.")
    _add_auth_args(p_sync)
    _add_filter_args(p_sync)
    _add_proxy_arg(p_sync)
    _add_timeout_arg(p_sync)
    p_sync.add_argument(
        "--concurrency",
        type=_positive_int,
        default=8,
        help="Number of worker threads (default: 8).",
    )
    p_sync.add_argument(
        "--max-rate",
        default=None,
        metavar="RATE",
        help="Max download rate per second (e.g. 10MB, 512KB).",
    )
    p_sync.add_argument(
        "--interactive-refresh",
        action="store_true",
        help="Prompt for a fresh cURL/token on stderr/stdin if a 401 occurs mid-run.",
    )
    p_sync.add_argument(
        "--dry-run",
        action="store_true",
        help="Inspect and plan without downloading files.",
    )
    p_sync.add_argument(
        "--verify-hash",
        action="store_true",
        help="Verify sha256Hash/sha1Hash on existing and downloaded files when available.",
    )
    p_sync.add_argument(
        "--quiet",
        action="store_true",
        help="Suppress per-file progress output.",
    )
    p_sync.add_argument(
        "--failed-manifest",
        default=None,
        metavar="PATH",
        help="Write failed items JSON manifest to PATH (e.g. failed.json).",
    )
    p_sync.set_defaults(func=_cmd_sync)

    p_retry = subparsers.add_parser(
        "retry",
        help="Retry failed items from a failed-manifest JSON file without re-walking the tree.",
    )
    p_retry.add_argument(
        "--failed-manifest",
        required=True,
        metavar="PATH",
        help="Path to the failed items JSON manifest.",
    )
    p_retry.add_argument("--dest", required=True, help="Destination directory.")
    _add_auth_args(p_retry)
    _add_proxy_arg(p_retry)
    _add_timeout_arg(p_retry)
    p_retry.add_argument(
        "--concurrency",
        type=_positive_int,
        default=8,
        help="Number of worker threads (default: 8).",
    )
    p_retry.add_argument(
        "--max-rate",
        default=None,
        metavar="RATE",
        help="Max download rate per second (e.g. 10MB, 512KB).",
    )
    p_retry.add_argument(
        "--interactive-refresh",
        action="store_true",
        help="Prompt for a fresh cURL/token on stderr/stdin if a 401 occurs mid-run.",
    )
    p_retry.add_argument(
        "--verify-hash",
        action="store_true",
        help="Verify sha256Hash/sha1Hash on existing and downloaded files when available.",
    )
    p_retry.add_argument(
        "--quiet",
        action="store_true",
        help="Suppress per-file progress output.",
    )
    p_retry.add_argument(
        "--out-manifest",
        default=None,
        metavar="PATH",
        help="Write any still-failing items JSON manifest to PATH.",
    )
    p_retry.set_defaults(func=_cmd_retry)

    return parser


def main(argv: list[str] | None = None) -> int:
    """CLI entrypoint for sharelift."""
    parser = build_parser()
    args = parser.parse_args(argv)
    try:
        return int(args.func(args))
    except KeyboardInterrupt:
        print("\nInterrupted.", file=sys.stderr)
        return 130
    except Exception as exc:
        print(f"error: {_sanitize_text(str(exc))}", file=sys.stderr)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
