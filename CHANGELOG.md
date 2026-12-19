# Changelog

All notable changes to **sharelift** are documented in this file.

## [Unreleased]

### Fixed
- Sanitize `access_token=` / `access_token%3D` query parameters, `Authorization: Bearer` values, and literal tokens from `SyncStats.failures`, `failed.json`, and progress events via a shared `sanitize_text` helper in `curl_parser.py` (also reused by `cli.py`).
- Retry downloads in `_download_one` on HTTP `429`, `5xx`, and transient `requests.RequestException` errors (connect and mid-stream) bounded by `client.max_retries` using `_retry_delay`, while preserving `401`/`403` URL/token refresh and not retrying non-retryable `4xx`.
- Create `.part` temp files alongside each destination file (`dest_path.parent`) for atomic same-filesystem `os.replace`, remove the shared `/tmp` `TemporaryDirectory`, and fail entries cleanly when `dest_path` is an existing directory.
- Verify downloaded byte counts against `Content-Length` (when `Content-Encoding` is absent or `identity`) and known entry size (`> 0`), retrying and refusing to replace the destination on truncated responses.
- Support `SHARELIFT_TOKEN` environment variable fallback in `_resolve_target` when `--token` is omitted with `--drive-url` (explicit `--token` takes precedence).
- Add thread-safe `SharePointV2Client.get_token()`, replace stale embedded `access_token` values when following `@odata.nextLink`, raise a clear `RuntimeError` in `_download_one` if the second `get_download_url()` returns `None` after a token refresh, and switch `_interactive_token_refresher` to `getpass.getpass()` with a clear non-TTY `ValueError`.
- Harden `_safe_dest_path` against leading slashes, backslashes, `..` segments, and Windows drive prefixes, and use `fnmatch.fnmatchcase` in `_matches_entry` for consistent case-sensitive glob matching across platforms.
- Add `skip_onenote` and a `visited_ids` cycle/shortcut guard to `walk_tree`, threading `skip_onenote` through `inspect_tree`, `build_tree`, and `sync_tree` so OneNote folder packages are skipped during traversal.
- Clear stale `failed_manifest` files by writing `[]` when a non-dry-run sync finishes with zero failures (leaving existing manifests untouched during `--dry-run`).
- Reject `max_rate <= 0` with `ValueError`, scale `iter_content` chunk size when `max_rate` is set (`min(chunk_size, max(8192, max_rate // 10))`), and extend `_retry_delay` to parse HTTP-date `Retry-After` headers, cap `Retry-After` delays at 120s, and add jitter.

## [0.2.0] - 2026-12-09

### Added
- `sharelift tree` subcommand (`--depth`, `--top`) to summarize folder sizes as an ASCII table or JSON.
- Size & type filters: `--min-size`, `--max-size` (supporting `B`, `KB`, `MB`, `GB`, `TB`), and `--skip-onenote` across `inspect`, `tree`, and `sync`.
- Bandwidth throttling via `--max-rate` (e.g., `10MB`) on `sync` and `retry`.
- HTTP/HTTPS proxy support via `--proxy` on `inspect`, `tree`, `sync`, and `retry`.
- Interactive mid-run token refresh (`--interactive-refresh`) on `sync` and `retry` when a token expires (`401`) during long transfers.
- `[project.urls]` metadata in `pyproject.toml` and automated GitHub Release workflow (`.github/workflows/release.yml`).

## [0.1.0] - 2026-12-09

### Added
- Initial release of `sharelift` for migrating files out of OAuth-locked SharePoint / OneDrive for Business using `_api/v2.0` browser tokens.
- `parse-curl`, `inspect`, `sync`, and `retry` CLI subcommands.
- Concurrent downloads with `.part` atomic writes, size-based resume, `sha256Hash`/`sha1Hash` verification (`--verify-hash`), `--include`/`--exclude` glob filters, and `failed.json` manifest support.
- Google Colab -> Google Drive migration guide (`docs/colab-guide.md`).
