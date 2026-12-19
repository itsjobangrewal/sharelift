# Changelog

All notable changes to **sharelift** are documented in this file.

## [Unreleased]

### Fixed
- Sanitize `access_token=` / `access_token%3D` query parameters, `Authorization: Bearer` values, and literal tokens from `SyncStats.failures`, `failed.json`, and progress events via a shared `sanitize_text` helper in `curl_parser.py` (also reused by `cli.py`).
- Retry downloads in `_download_one` on HTTP `429`, `5xx`, and transient `requests.RequestException` errors (connect and mid-stream) bounded by `client.max_retries` using `_retry_delay`, while preserving `401`/`403` URL/token refresh and not retrying non-retryable `4xx`.
- Create `.part` temp files alongside each destination file (`dest_path.parent`) for atomic same-filesystem `os.replace`, remove the shared `/tmp` `TemporaryDirectory`, and fail entries cleanly when `dest_path` is an existing directory.
- Verify downloaded byte counts against `Content-Length` (when `Content-Encoding` is absent or `identity`) and known entry size (`> 0`), retrying and refusing to replace the destination on truncated responses.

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
