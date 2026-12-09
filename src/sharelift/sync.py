"""Tree inspection and concurrent file synchronization for sharelift."""

from __future__ import annotations

import json
import os
import shutil
import tempfile
import threading
import time
from collections.abc import Callable
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass, field
from pathlib import Path, PurePosixPath
from typing import Any

from sharelift.client import SharePointV2Client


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


def _safe_dest_path(dest_root: Path, rel_path: str) -> Path:
    """Resolve rel_path under dest_root while preventing path traversal."""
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


def inspect_tree(client: SharePointV2Client, root_item_id: str = "root") -> dict[str, Any]:
    """Walk the remote SharePoint tree and return summary counts and size."""
    files, folder_count, total_bytes = client.walk_tree(root_item_id=root_item_id)
    return {
        "root_item_id": root_item_id,
        "file_count": len(files),
        "folder_count": folder_count,
        "total_bytes": total_bytes,
        "total_gb": round(total_bytes / (1024**3), 4),
    }


def _download_one(
    client: SharePointV2Client,
    entry: dict[str, Any],
    dest_path: Path,
    tmp_dir: Path,
    chunk_size: int,
) -> int:
    """Stream one file to a .part temp file, refreshing downloadUrl once on 401/403."""
    item_id = str(entry.get("id") or "")
    download_url = entry.get("download_url")
    if not download_url:
        if not item_id:
            raise RuntimeError("File entry missing both download_url and id.")
        download_url = client.get_download_url(item_id)
    if not download_url:
        raise RuntimeError(f"No @content.downloadUrl available for item {item_id!r}.")

    dest_path.parent.mkdir(parents=True, exist_ok=True)
    fd, part_name = tempfile.mkstemp(prefix="dl_", suffix=".part", dir=str(tmp_dir))
    os.close(fd)
    part_path = Path(part_name)

    try:
        resp = client.session.get(download_url, stream=True, timeout=client.timeout)
        if resp.status_code in (401, 403) and item_id:
            resp.close()
            refreshed = client.get_download_url(item_id)
            if not refreshed:
                raise RuntimeError(
                    f"Failed to refresh @content.downloadUrl for item {item_id!r} "
                    f"after HTTP {resp.status_code}."
                )
            resp = client.session.get(refreshed, stream=True, timeout=client.timeout)

        with resp:
            resp.raise_for_status()
            written = 0
            with part_path.open("wb") as fh:
                for chunk in resp.iter_content(chunk_size=chunk_size):
                    if chunk:
                        fh.write(chunk)
                        written += len(chunk)

        try:
            os.replace(part_path, dest_path)
        except OSError:
            shutil.move(str(part_path), str(dest_path))

        return written
    except Exception:
        part_path.unlink(missing_ok=True)
        raise


def sync_tree(
    client: SharePointV2Client,
    dest_dir: str,
    root_item_id: str = "root",
    concurrency: int = 8,
    chunk_size: int = 4 * 1024 * 1024,
    dry_run: bool = False,
    failed_manifest: str | None = None,
    progress_cb: Callable[[dict[str, Any]], None] | None = None,
) -> SyncStats:
    """Synchronize a SharePoint drive tree to dest_dir."""
    start = time.monotonic()
    files, _folder_count, total_bytes = client.walk_tree(root_item_id=root_item_id)
    dest_root = Path(dest_dir).resolve()

    stats = SyncStats(
        total_files=len(files),
        total_bytes=total_bytes,
    )
    lock = threading.Lock()

    to_download: list[tuple[dict[str, Any], Path]] = []
    for entry in files:
        rel_path = str(entry["rel_path"])
        expected_size = int(entry.get("size") or 0)
        try:
            dest_path = _safe_dest_path(dest_root, rel_path)
        except ValueError as exc:
            with lock:
                stats.failed_files += 1
                stats.failures.append(
                    {
                        "id": entry.get("id"),
                        "rel_path": rel_path,
                        "size": expected_size,
                        "error": str(exc),
                    }
                )
            continue

        if (
            dest_path.exists()
            and dest_path.is_file()
            and dest_path.stat().st_size == expected_size
        ):
            stats.skipped_files += 1
            if progress_cb is not None:
                progress_cb(
                    {
                        "status": "skipped",
                        "rel_path": rel_path,
                        "size": expected_size,
                    }
                )
            continue

        if dry_run:
            if progress_cb is not None:
                progress_cb(
                    {
                        "status": "dry_run",
                        "rel_path": rel_path,
                        "size": expected_size,
                    }
                )
            continue

        to_download.append((entry, dest_path))

    if not dry_run and to_download:
        dest_root.mkdir(parents=True, exist_ok=True)
        with tempfile.TemporaryDirectory(prefix="sharelift_tmp_") as tmp_dir_str:
            tmp_dir = Path(tmp_dir_str)
            workers = max(1, concurrency)
            with ThreadPoolExecutor(max_workers=workers) as pool:
                future_map = {
                    pool.submit(
                        _download_one,
                        client,
                        entry,
                        dest_path,
                        tmp_dir,
                        chunk_size,
                    ): entry
                    for entry, dest_path in to_download
                }

                for future in as_completed(future_map):
                    entry = future_map[future]
                    rel_path = str(entry["rel_path"])
                    expected_size = int(entry.get("size") or 0)
                    try:
                        written = future.result()
                        with lock:
                            stats.transferred_files += 1
                            stats.transferred_bytes += written
                        if progress_cb is not None:
                            progress_cb(
                                {
                                    "status": "transferred",
                                    "rel_path": rel_path,
                                    "size": written,
                                }
                            )
                    except Exception as exc:
                        with lock:
                            stats.failed_files += 1
                            stats.failures.append(
                                {
                                    "id": entry.get("id"),
                                    "rel_path": rel_path,
                                    "size": expected_size,
                                    "error": str(exc),
                                }
                            )
                        if progress_cb is not None:
                            progress_cb(
                                {
                                    "status": "failed",
                                    "rel_path": rel_path,
                                    "size": expected_size,
                                    "error": str(exc),
                                }
                            )

    stats.elapsed_seconds = round(time.monotonic() - start, 3)

    if failed_manifest and stats.failures:
        manifest_path = Path(failed_manifest)
        manifest_path.parent.mkdir(parents=True, exist_ok=True)
        manifest_path.write_text(
            json.dumps(stats.failures, indent=2),
            encoding="utf-8",
        )

    return stats
