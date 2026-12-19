# Changelog

All notable changes to **sharelift** are documented in this file.

## [Unreleased]

### Added
- End-to-end example (`docs/example.md`) covering cURL verification, inspection, dry-run preview, sync, failure retry, and cleanup with sanitized sample output.

## [0.3.0] - 2026-12-19

### Added
- `sharelift.__version__` (via `importlib.metadata.version("sharelift")` with fallback) exported in `__all__`, CLI `--version` flag, `python -m sharelift` entry point (`__main__.py`), and `py.typed` PEP 561 marker included in wheel package data.
- `--timeout` option (float seconds, default `60.0`, validated `> 0`) on `inspect`, `tree`, `sync`, and `retry`, with HTTP connection pool sizing scaled via `max(16, concurrency)` for `sync` and `retry`.
- `SharePointV2Client.close()` and context manager (`__enter__`/`__exit__`) support, used by CLI commands to close sessions cleanly.
- `--curl` / `--curl-file` flag aliases on `parse-curl` (keeping `--input` / `--file`).
- PEP 639 license metadata (`license = "MIT"`, `license-files = ["LICENSE"]`), `keywords`, `classifiers`, and `Changelog` URL in `pyproject.toml`.
- CI matrix coverage on `windows-latest` (Python 3.12) and a `packaging` job running `python -m build`, `twine check`, and an installed-wheel `--version` smoke test.
- Release workflow test gate, tag/version consistency check, shared `dist` artifact upload, least-privilege per-job permissions, and PyPI Trusted Publishing job (`pypa/gh-action-pypi-publish@release/v1`).

### Changed
- Validate `--concurrency >= 1` and `--top >= 0` in both CLI argument parsing and library functions (`build_tree`, `_run_sync_entries`).
- Catch `KeyboardInterrupt` in `cli.main()` and exit with status `130`.
- Warn on stderr in CLI commands when targeting plaintext `http://` URLs for non-localhost hosts.
- Replace `<owner>` placeholder with `itsjobangrewal` in `docs/colab-guide.md`.

### Fixed
- URL-encode `item_id` (`urllib.parse.quote(..., safe="")`) in `SharePointV2Client.list_children` and `get_download_url`.
- Raise a sanitized `RuntimeError` mentioning non-JSON responses in `_get_json` when a 2xx body is not valid JSON (e.g., an HTML login page).
- Handle Windows CMD caret-escaped quotes (`^"`) in `_normalize_curl_text`.
- Reject path-addressed SharePoint URLs (`/drives/<id>/root:/Some/Path:/children`) with a clear `ValueError` instead of silently resolving `item_id="root"`.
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
