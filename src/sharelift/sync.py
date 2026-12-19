"""Tree inspection, folder breakdown, and concurrent file synchronization for sharelift."""

from __future__ import annotations

import fnmatch
import hashlib
import json
import os
import re
import tempfile
import threading
import time
from collections.abc import Callable
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass, field
from pathlib import Path, PurePosixPath
from typing import Any

import requests

from sharelift.client import SharePointV2Client, _retry_delay
from sharelift.curl_parser import sanitize_text

_SIZE_RE = re.compile(r"^\s*([+-]?\d+(?:\.\d+)?)\s*([a-zA-Z]*)\s*$")
_SIZE_UNITS: dict[str, int] = {
    "": 1,
    "b": 1,
    "k": 1024,
    "kb": 1024,
    "m": 1024**2,
    "mb": 1024**2,
    "g": 1024**3,
    "gb": 1024**3,
    "t": 1024**4,
    "tb": 1024**4,
}


def parse_size(spec: str) -> int:
    """Parse a human size or rate string (e.g. '10MB', '1.5G', '512K') into bytes."""
    if not isinstance(spec, str) or not spec.strip():
        raise ValueError(f"Invalid size specification: {spec!r}")
    match = _SIZE_RE.match(spec)
    if not match:
        raise ValueError(f"Invalid size specification: {spec!r}")
    number = float(match.group(1))
    unit = match.group(2).lower()
    if number < 0:
        raise ValueError(f"Size must be non-negative: {spec!r}")
    if unit not in _SIZE_UNITS:
        raise ValueError(f"Unknown size unit {unit!r} in {spec!r}")
    return int(number * _SIZE_UNITS[unit])


class RateLimiter:
    """Thread-safe aggregate byte rate limiter across download workers."""

    def __init__(self, bytes_per_sec: int) -> None:
        if bytes_per_sec <= 0:
            raise ValueError("bytes_per_sec must be a positive integer.")
        self.bytes_per_sec = bytes_per_sec
        self._lock = threading.Lock()
        self._next_time = time.monotonic()

    def acquire(self, num_bytes: int) -> None:
        """Sleep as needed so aggregate throughput stays within bytes_per_sec."""
        if num_bytes <= 0:
            return
        duration = num_bytes / self.bytes_per_sec
        with self._lock:
            now = time.monotonic()
            if self._next_time < now:
                self._next_time = now
            wait = self._next_time - now
            self._next_time += duration
        if wait > 0:
            time.sleep(wait)


@dataclass
class SyncStats:
    """Summary statistics for a sharelift sync run."""

    total_files: int = 0
    skipped_files: int = 0
    transferred_files: int = 0
    failed_files: int = 0
    total_bytes: int = 0
    transferred_bytes: int = 0
    elapsed_seconds: float = 0.0
    failures: list[dict[str, Any]] = field(default_factory=list)


_WIN_DRIVE_RE = re.compile(r"^[A-Za-z]:")


def _safe_dest_path(dest_root: Path, rel_path: str) -> Path:
    """Resolve rel_path under dest_root while preventing path traversal."""
    if not rel_path or rel_path.startswith(("/", "\\")) or "\\" in rel_path:
        raise ValueError(f"Unsafe relative path: {rel_path!r}")
    if _WIN_DRIVE_RE.match(rel_path):
        raise ValueError(f"Unsafe relative path: {rel_path!r}")
    posix = PurePosixPath(rel_path)
    parts = [p for p in posix.parts if p not in ("", ".", "/")]
    if not parts or any(p == ".." for p in parts):
        raise ValueError(f"Unsafe relative path: {rel_path!r}")
    candidate = (dest_root / Path(*parts)).resolve()
    try:
        candidate.relative_to(dest_root.resolve())
    except ValueError as exc:
        raise ValueError(f"Path escapes destination directory: {rel_path!r}") from exc
    return candidate


def _matches_entry(
    entry: dict[str, Any],
    include: list[str] | None,
    exclude: list[str] | None,
    min_size: int | None,
    max_size: int | None,
    skip_onenote: bool,
) -> bool:
    """Return True if a file entry passes glob, size, and OneNote filters."""
    if skip_onenote and entry.get("is_onenote"):
        return False
    size = int(entry.get("size") or 0)
    if min_size is not None and size < min_size:
        return False
    if max_size is not None and size > max_size:
        return False
    rel_path = str(entry["rel_path"])
    if exclude and any(fnmatch.fnmatchcase(rel_path, pat) for pat in exclude):
        return False
    if include:
        return any(fnmatch.fnmatchcase(rel_path, pat) for pat in include)
    return True


def _filter_entries(
    files: list[dict[str, Any]],
    include: list[str] | None = None,
    exclude: list[str] | None = None,
    min_size: int | None = None,
    max_size: int | None = None,
    skip_onenote: bool = False,
) -> list[dict[str, Any]]:
    """Filter file entries by glob, size bounds, and OneNote exclusion."""
    if (
        not include
        and not exclude
        and min_size is None
        and max_size is None
        and not skip_onenote
    ):
        return files
    return [
        f
        for f in files
        if _matches_entry(f, include, exclude, min_size, max_size, skip_onenote)
    ]


def _select_hash_spec(hashes: dict[str, Any] | None) -> tuple[str, str] | None:
    """Pick preferred (algorithm, expected_hex) from SharePoint file hashes."""
    if not isinstance(hashes, dict):
        return None
    sha256 = hashes.get("sha256Hash")
    if isinstance(sha256, str) and sha256.strip():
        return ("sha256", sha256.strip().lower())
    sha1 = hashes.get("sha1Hash")
    if isinstance(sha1, str) and sha1.strip():
        return ("sha1", sha1.strip().lower())
    return None


def _compute_file_hash(path: Path, algo: str, chunk_size: int = 1024 * 1024) -> str:
    """Compute lowercase hex digest of a file."""
    hasher = hashlib.new(algo)
    with path.open("rb") as fh:
        while chunk := fh.read(chunk_size):
            hasher.update(chunk)
    return hasher.hexdigest().lower()


def _existing_matches(
    dest_path: Path,
    expected_size: int,
    hashes: dict[str, Any] | None,
    verify_hash: bool,
) -> bool:
    """Check whether dest_path already matches expected size (and hash if verify_hash)."""
    if not (dest_path.exists() and dest_path.is_file()):
        return False
    if dest_path.stat().st_size != expected_size:
        return False
    if not verify_hash:
        return True
    spec = _select_hash_spec(hashes)
    if spec is None:
        return True
    algo, expected_hex = spec
    return _compute_file_hash(dest_path, algo) == expected_hex


def inspect_tree(
    client: SharePointV2Client,
    root_item_id: str = "root",
    include: list[str] | None = None,
    exclude: list[str] | None = None,
    min_size: int | None = None,
    max_size: int | None = None,
    skip_onenote: bool = False,
) -> dict[str, Any]:
    """Walk the remote SharePoint tree and return summary counts and size."""
    files, folder_count, _total_bytes = client.walk_tree(
        root_item_id=root_item_id,
        skip_onenote=skip_onenote,
    )
    filtered = _filter_entries(
        files,
        include=include,
        exclude=exclude,
        min_size=min_size,
        max_size=max_size,
        skip_onenote=skip_onenote,
    )
    total_bytes = sum(int(f.get("size") or 0) for f in filtered)
    return {
        "root_item_id": root_item_id,
        "file_count": len(filtered),
        "folder_count": folder_count,
        "total_bytes": total_bytes,
        "total_gb": round(total_bytes / (1024**3), 4),
    }


def build_tree(
    client: SharePointV2Client,
    root_item_id: str = "root",
    include: list[str] | None = None,
    exclude: list[str] | None = None,
    min_size: int | None = None,
    max_size: int | None = None,
    skip_onenote: bool = False,
    depth: int = 2,
    top: int = 15,
) -> dict[str, Any]:
    """Aggregate filtered remote files by folder path up to `depth`, sorted by size."""
    if top < 0:
        raise ValueError("top must be >= 0.")
    files, _folder_count, _total_bytes = client.walk_tree(
        root_item_id=root_item_id,
        skip_onenote=skip_onenote,
    )
    filtered = _filter_entries(
        files,
        include=include,
        exclude=exclude,
        min_size=min_size,
        max_size=max_size,
        skip_onenote=skip_onenote,
    )

    buckets: dict[str, list[int]] = {}
    total_bytes = 0
    for entry in filtered:
        size = int(entry.get("size") or 0)
        total_bytes += size
        parts = PurePosixPath(str(entry["rel_path"])).parts[:-1]
        if depth <= 0 or not parts:
            folder_key = "/"
        else:
            folder_key = "/".join(parts[:depth])
        bucket = buckets.setdefault(folder_key, [0, 0])
        bucket[0] += 1
        bucket[1] += size

    sorted_items = sorted(buckets.items(), key=lambda kv: (-kv[1][1], kv[0]))
    if top > 0:
        sorted_items = sorted_items[:top]

    folders = [
        {
            "path": path,
            "file_count": counts[0],
            "total_bytes": counts[1],
            "total_gb": round(counts[1] / (1024**3), 4),
        }
        for path, counts in sorted_items
    ]
    return {
        "root_item_id": root_item_id,
        "total_files": len(filtered),
        "total_bytes": total_bytes,
        "total_gb": round(total_bytes / (1024**3), 4),
        "folders": folders,
    }


class _IncompleteDownloadError(RuntimeError):
    """Raised when a downloaded body length does not match expected byte counts."""


def _verify_download_size(
    rel_path: str,
    written: int,
    resp: requests.Response,
    expected_size: int | None,
) -> None:
    """Validate downloaded byte count against Content-Length and known entry size."""
    content_encoding = (resp.headers.get("Content-Encoding") or "").strip().lower()
    content_length_raw = resp.headers.get("Content-Length")
    if content_length_raw is not None and content_encoding in ("", "identity"):
        try:
            content_length = int(content_length_raw.strip())
        except ValueError:
            content_length = None
        if content_length is not None and written != content_length:
            raise _IncompleteDownloadError(
                f"Incomplete download for {rel_path}: "
                f"received {written} bytes, expected Content-Length {content_length}"
            )
    if expected_size is not None and expected_size > 0 and written != expected_size:
        raise _IncompleteDownloadError(
            f"Size mismatch for {rel_path}: "
            f"received {written} bytes, expected {expected_size}"
        )


def _download_one(
    client: SharePointV2Client,
    entry: dict[str, Any],
    dest_path: Path,
    chunk_size: int,
    verify_hash: bool = False,
    rate_limiter: RateLimiter | None = None,
) -> int:
    """Stream one file to a .part file beside dest_path with retries and size checks."""
    if dest_path.exists() and dest_path.is_dir():
        raise IsADirectoryError(f"Destination path is a directory: {dest_path}")

    item_id = str(entry.get("id") or "")
    rel_path = str(entry.get("rel_path") or "")
    raw_size = entry.get("size")
    expected_size = int(raw_size) if raw_size is not None else None
    download_url = entry.get("download_url")
    if not download_url:
        if not item_id:
            raise RuntimeError("File entry missing both download_url and id.")
        download_url = client.get_download_url(item_id)
    if not download_url:
        raise RuntimeError(f"No @content.downloadUrl available for item {item_id!r}.")

    hash_spec = _select_hash_spec(entry.get("hashes")) if verify_hash else None

    dest_path.parent.mkdir(parents=True, exist_ok=True)
    fd, part_name = tempfile.mkstemp(
        prefix=".sharelift_", suffix=".part", dir=str(dest_path.parent)
    )
    os.close(fd)
    part_path = Path(part_name)

    current_url = download_url
    refreshed_auth = False

    try:
        for attempt in range(client.max_retries + 1):
            try:
                resp = client.session.get(
                    current_url, stream=True, timeout=client.timeout
                )
                if resp.status_code in (401, 403) and item_id and not refreshed_auth:
                    failed_token = client.get_token()
                    status_code = resp.status_code
                    resp.close()
                    refreshed = client.get_download_url(item_id)
                    if not refreshed:
                        raise RuntimeError(
                            f"Failed to refresh @content.downloadUrl for item {item_id!r} "
                            f"after HTTP {status_code}."
                        )
                    current_url = refreshed
                    resp = client.session.get(
                        current_url, stream=True, timeout=client.timeout
                    )
                    if resp.status_code == 401 and client.refresh_token_once(failed_token):
                        resp.close()
                        refreshed = client.get_download_url(item_id)
                        if not refreshed:
                            raise RuntimeError(
                                f"Failed to refresh @content.downloadUrl for item {item_id!r} "
                                "after token refresh."
                            )
                        current_url = refreshed
                        resp = client.session.get(
                            current_url, stream=True, timeout=client.timeout
                        )
                    refreshed_auth = True

                with resp:
                    if resp.status_code == 429 or 500 <= resp.status_code < 600:
                        if attempt >= client.max_retries:
                            resp.raise_for_status()
                        delay = _retry_delay(resp, attempt)
                        time.sleep(delay)
                        continue

                    resp.raise_for_status()
                    written = 0
                    hasher = hashlib.new(hash_spec[0]) if hash_spec else None
                    with part_path.open("wb") as fh:
                        for chunk in resp.iter_content(chunk_size=chunk_size):
                            if chunk:
                                if rate_limiter is not None:
                                    rate_limiter.acquire(len(chunk))
                                fh.write(chunk)
                                written += len(chunk)
                                if hasher is not None:
                                    hasher.update(chunk)

                    _verify_download_size(rel_path, written, resp, expected_size)

                break
            except requests.HTTPError:
                raise
            except (requests.RequestException, _IncompleteDownloadError):
                if attempt >= client.max_retries:
                    raise
                time.sleep(_retry_delay(None, attempt))
                continue
        else:
            raise RuntimeError("Unexpected retry loop exit")  # pragma: no cover

        if hash_spec is not None and hasher is not None:
            actual_hex = hasher.hexdigest().lower()
            if actual_hex != hash_spec[1]:
                raise ValueError(
                    f"Hash mismatch ({hash_spec[0]}) for {rel_path}: "
                    f"expected {hash_spec[1]}, got {actual_hex}"
                )

        os.replace(part_path, dest_path)
        return written
    except Exception:
        part_path.unlink(missing_ok=True)
        raise


def _build_progress_event(
    status: str,
    rel_path: str,
    size: int,
    transferred_bytes: int,
    target_bytes: int,
    start_time: float,
    error: str | None = None,
) -> dict[str, Any]:
    """Construct a progress callback payload with throughput and ETA when available."""
    event: dict[str, Any] = {
        "status": status,
        "rel_path": rel_path,
        "size": size,
    }
    if error is not None:
        event["error"] = error
    if transferred_bytes > 0:
        elapsed = max(1e-6, time.monotonic() - start_time)
        bytes_per_sec = transferred_bytes / elapsed
        event["transferred_bytes"] = transferred_bytes
        event["total_bytes"] = target_bytes
        event["mb_per_sec"] = round(bytes_per_sec / (1024 * 1024), 2)
        remaining_bytes = max(0, target_bytes - transferred_bytes)
        event["eta_seconds"] = round(remaining_bytes / bytes_per_sec, 1)
    return event


def _run_sync_entries(
    client: SharePointV2Client,
    files: list[dict[str, Any]],
    dest_dir: str,
    concurrency: int = 8,
    chunk_size: int = 4 * 1024 * 1024,
    dry_run: bool = False,
    verify_hash: bool = False,
    max_rate: int | None = None,
    failed_manifest: str | None = None,
    progress_cb: Callable[[dict[str, Any]], None] | None = None,
) -> SyncStats:
    """Execute sync over a prepared list of file entries."""
    if concurrency < 1:
        raise ValueError("concurrency must be >= 1.")
    start = time.monotonic()
    dest_root = Path(dest_dir).resolve()
    total_bytes = sum(int(f.get("size") or 0) for f in files)
    if max_rate is not None:
        if max_rate <= 0:
            raise ValueError("max_rate must be a positive integer.")
        rate_limiter: RateLimiter | None = RateLimiter(max_rate)
        effective_chunk_size = min(chunk_size, max(8192, max_rate // 10))
    else:
        rate_limiter = None
        effective_chunk_size = chunk_size

    stats = SyncStats(
        total_files=len(files),
        total_bytes=total_bytes,
    )
    lock = threading.Lock()

    to_download: list[tuple[dict[str, Any], Path]] = []
    for entry in files:
        rel_path = str(entry["rel_path"])
        expected_size = int(entry.get("size") or 0)
        hashes = entry.get("hashes") if isinstance(entry.get("hashes"), dict) else {}
        try:
            dest_path = _safe_dest_path(dest_root, rel_path)
        except ValueError as exc:
            error_msg = sanitize_text(str(exc), client.get_token())
            with lock:
                stats.failed_files += 1
                stats.failures.append(
                    {
                        "id": entry.get("id"),
                        "rel_path": rel_path,
                        "size": expected_size,
                        "hashes": hashes,
                        "error": error_msg,
                    }
                )
            continue

        if _existing_matches(dest_path, expected_size, hashes, verify_hash):
            stats.skipped_files += 1
            if progress_cb is not None:
                progress_cb(
                    _build_progress_event(
                        "skipped",
                        rel_path,
                        expected_size,
                        stats.transferred_bytes,
                        total_bytes,
                        start,
                    )
                )
            continue

        if dry_run:
            if progress_cb is not None:
                progress_cb(
                    _build_progress_event(
                        "dry_run",
                        rel_path,
                        expected_size,
                        stats.transferred_bytes,
                        total_bytes,
                        start,
                    )
                )
            continue

        to_download.append((entry, dest_path))

    target_download_bytes = sum(int(e.get("size") or 0) for e, _ in to_download)

    if not dry_run and to_download:
        dest_root.mkdir(parents=True, exist_ok=True)
        workers = max(1, concurrency)
        with ThreadPoolExecutor(max_workers=workers) as pool:
            future_map = {
                pool.submit(
                    _download_one,
                    client,
                    entry,
                    dest_path,
                    effective_chunk_size,
                    verify_hash,
                    rate_limiter,
                ): entry
                for entry, dest_path in to_download
            }

            for future in as_completed(future_map):
                entry = future_map[future]
                rel_path = str(entry["rel_path"])
                expected_size = int(entry.get("size") or 0)
                hashes = (
                    entry.get("hashes") if isinstance(entry.get("hashes"), dict) else {}
                )
                try:
                    written = future.result()
                    with lock:
                        stats.transferred_files += 1
                        stats.transferred_bytes += written
                        transferred_now = stats.transferred_bytes
                    if progress_cb is not None:
                        progress_cb(
                            _build_progress_event(
                                "transferred",
                                rel_path,
                                written,
                                transferred_now,
                                target_download_bytes,
                                start,
                            )
                        )
                except Exception as exc:
                    error_msg = sanitize_text(str(exc), client.get_token())
                    with lock:
                        stats.failed_files += 1
                        stats.failures.append(
                            {
                                "id": entry.get("id"),
                                "rel_path": rel_path,
                                "size": expected_size,
                                "hashes": hashes,
                                "error": error_msg,
                            }
                        )
                        transferred_now = stats.transferred_bytes
                    if progress_cb is not None:
                        progress_cb(
                            _build_progress_event(
                                "failed",
                                rel_path,
                                expected_size,
                                transferred_now,
                                target_download_bytes,
                                start,
                                error=error_msg,
                            )
                        )

    stats.elapsed_seconds = round(time.monotonic() - start, 3)

    if failed_manifest and not dry_run:
        manifest_path = Path(failed_manifest)
        manifest_path.parent.mkdir(parents=True, exist_ok=True)
        manifest_path.write_text(
            json.dumps(stats.failures, indent=2),
            encoding="utf-8",
        )

    return stats


def sync_tree(
    client: SharePointV2Client,
    dest_dir: str,
    root_item_id: str = "root",
    concurrency: int = 8,
    chunk_size: int = 4 * 1024 * 1024,
    dry_run: bool = False,
    failed_manifest: str | None = None,
    progress_cb: Callable[[dict[str, Any]], None] | None = None,
    include: list[str] | None = None,
    exclude: list[str] | None = None,
    verify_hash: bool = False,
    min_size: int | None = None,
    max_size: int | None = None,
    skip_onenote: bool = False,
    max_rate: int | None = None,
) -> SyncStats:
    """Synchronize a SharePoint drive tree to dest_dir."""
    files, _folder_count, _total_bytes = client.walk_tree(
        root_item_id=root_item_id,
        skip_onenote=skip_onenote,
    )
    filtered = _filter_entries(
        files,
        include=include,
        exclude=exclude,
        min_size=min_size,
        max_size=max_size,
        skip_onenote=skip_onenote,
    )
    return _run_sync_entries(
        client=client,
        files=filtered,
        dest_dir=dest_dir,
        concurrency=concurrency,
        chunk_size=chunk_size,
        dry_run=dry_run,
        verify_hash=verify_hash,
        max_rate=max_rate,
        failed_manifest=failed_manifest,
        progress_cb=progress_cb,
    )


def retry_failed(
    client: SharePointV2Client,
    failed_manifest_path: str,
    dest_dir: str,
    concurrency: int = 8,
    chunk_size: int = 4 * 1024 * 1024,
    verify_hash: bool = False,
    max_rate: int | None = None,
    failed_manifest: str | None = None,
    progress_cb: Callable[[dict[str, Any]], None] | None = None,
) -> SyncStats:
    """Retry only the failed entries recorded in a failed_manifest JSON file."""
    raw = Path(failed_manifest_path).read_text(encoding="utf-8")
    data = json.loads(raw)
    if not isinstance(data, list):
        raise ValueError(f"Expected a JSON list in {failed_manifest_path!r}.")

    entries: list[dict[str, Any]] = []
    for item in data:
        if not isinstance(item, dict) or "rel_path" not in item:
            raise ValueError(f"Invalid manifest entry in {failed_manifest_path!r}: {item!r}")
        entries.append(
            {
                "id": item.get("id"),
                "rel_path": item["rel_path"],
                "size": int(item.get("size") or 0),
                "download_url": item.get("download_url"),
                "hashes": item.get("hashes") if isinstance(item.get("hashes"), dict) else {},
            }
        )

    return _run_sync_entries(
        client=client,
        files=entries,
        dest_dir=dest_dir,
        concurrency=concurrency,
        chunk_size=chunk_size,
        dry_run=False,
        verify_hash=verify_hash,
        max_rate=max_rate,
        failed_manifest=failed_manifest,
        progress_cb=progress_cb,
    )
