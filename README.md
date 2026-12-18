# sharelift

[![CI](https://github.com/itsjobangrewal/sharelift/actions/workflows/ci.yml/badge.svg)](https://github.com/itsjobangrewal/sharelift/actions/workflows/ci.yml)

**Lift your files out of OAuth-locked SharePoint / OneDrive for Business — no Azure AD app required.**

---

## Why `sharelift` exists

Many university and enterprise Microsoft 365 tenants block third-party OAuth apps (including `rclone`, custom Azure AD app registrations, and external sync clients) with *"Need admin approval"*. When you are graduating, leaving a job, or simply trying to back up your own files, you are often left with nothing but a browser session.

`sharelift` bridges that gap. Instead of registering an Azure AD application, it uses the short-lived `_api/v2.0` `access_token` already issued to your own browser session—allowing you to inspect and concurrently sync entire folder trees to local disk or Google Drive (via Colab) with automatic retries, atomic `.part` writes, and size-based resume.

---

## Features

- **Zero Azure AD setup** — works with a pasted cURL or URL from your browser's Network tab.
- **Resumable & atomic** — streams to temporary `.part` files and skips files already on disk with matching byte size.
- **Concurrent & resilient** — configurable worker pool, `429 Retry-After` / `5xx` exponential backoff, and automatic `@content.downloadUrl` refresh on `401`/`403`.
- **Token-safe by design** — raw tokens are never written to disk or printed to stdout/stderr (`redact_token()` everywhere).
- **Filtered & verifiable** — `--include` / `--exclude` glob filters, `--min-size` / `--max-size`, `--skip-onenote`, and optional `--verify-hash` (`sha256Hash` / `sha1Hash`) integrity checks.
- **Throttled, proxied & interactive** — `--max-rate` bandwidth caps, `--proxy` routing, and `--interactive-refresh` for mid-run token renewal.
- **Failure manifest & retry** — optionally writes a `failed.json` report and lets you retry only failed items via `sharelift retry`.

---

## Quick Start

### Install

```bash
pip install git+https://github.com/itsjobangrewal/sharelift.git
```

Or for local development:

```bash
pip install -e ".[dev]"
```

*(Moving files directly to Google Drive? See the [Google Colab Migration Guide](docs/colab-guide.md).)*

---

## How to Grab Your `_api/v2.0` cURL from DevTools

1. Open your SharePoint or OneDrive for Business folder in your browser.
2. Open **DevTools** (`F12`) -> **Network** tab.
3. Filter for `_api/v2.0`.
4. Navigate into the folder you want to export (or refresh).
5. Right-click a matching request (e.g., `.../_api/v2.0/drives/<DRIVE_ID>/items/<ITEM_ID>/children?...`) -> **Copy** -> **Copy as cURL** (bash or Windows cmd).

---

## CLI Usage

### 1. Parse & Verify a cURL Command

Check that your cURL parses cleanly, inspect the `drive_base` and `item_id`, and see whether the token is still valid (the token itself is redacted):

```bash
sharelift parse-curl --input "curl 'https://contoso.sharepoint.com/sites/TeamSite/_api/v2.0/drives/b!exampleDriveId/items/01EXAMPLEITEM/children?access_token=eyJ...'"
```

Or read from a temporary file (e.g., `curl.txt`, which you can delete afterward) or stdin:

```bash
sharelift parse-curl --file curl.txt --json
```

### 2. Inspect a Folder Tree

Walk the folder hierarchy and print file count, folder count, and total size in GB:

```bash
sharelift inspect --curl-file curl.txt
```

You can also pass `--drive-url` and `--token` explicitly, filter paths with `--include` / `--exclude` (repeatable globs; `--exclude` wins if both match), override `--root-id`, or output JSON with `--json`:

```bash
sharelift inspect \
  --drive-url "https://contoso.sharepoint.com/sites/TeamSite/_api/v2.0/drives/b!exampleDriveId" \
  --token "$SHARELIFT_TOKEN" \
  --root-id root \
  --include "*.pdf" \
  --exclude "Archive/*" \
  --json
```

### 3. Summarize Folder Sizes (`tree`)

Inspect the largest folders up to a given `--depth` (default `2`) and `--top` count (default `15`) as an ASCII table or JSON:

```bash
sharelift tree --curl-file curl.txt --depth 2 --top 15 --skip-onenote
```

### 4. Sync Files to Disk

Download the folder tree concurrently with live progress (`transferred/total GB | MB/s | ETA`), optional hash verification, size/type/glob filters, bandwidth throttling (`--max-rate`), proxy support (`--proxy`), and interactive token renewal (`--interactive-refresh`):

```bash
sharelift sync \
  --dest ./my-backup \
  --curl-file curl.txt \
  --concurrency 8 \
  --verify-hash \
  --min-size 1MB \
  --max-size 2GB \
  --skip-onenote \
  --max-rate 10MB \
  --interactive-refresh \
  --exclude "*.tmp" \
  --failed-manifest failed.json
```

You can also route requests through an HTTP/HTTPS proxy with `--proxy http://127.0.0.1:8080` (supported on `inspect`, `tree`, `sync`, and `retry`).

Preview what would be downloaded without writing files (or pass `--quiet` to suppress per-file progress):

```bash
sharelift sync --dest ./my-backup --curl-file curl.txt --dry-run
```

`sharelift sync` exits with code `0` when all files succeed (or are skipped) and `1` if any files fail.

### 5. Retry Failed Files

If a sync run recorded failures in `failed.json` (for example, after a token expired), grab a fresh cURL and retry only those failed items without re-walking the entire tree:

```bash
sharelift retry \
  --failed-manifest failed.json \
  --dest ./my-backup \
  --curl-file fresh_curl.txt \
  --verify-hash \
  --max-rate 10MB \
  --interactive-refresh \
  --out-manifest still_failed.json
```

---

## End-to-End Example

Below is a full worked flow using placeholder tenant and file names (`contoso.sharepoint.com`, `TeamSite`).

### 1. Save your DevTools cURL and verify the token

Save the copied cURL command to `curl.txt`, then run `parse-curl` to confirm the drive URL, root item ID, and token validity:

```bash
$ sharelift parse-curl --file curl.txt
drive_base : https://contoso.sharepoint.com/sites/TeamSite/_api/v2.0/drives/b!exampleDriveId
item_id    : 01EXAMPLEITEM
token      : eyJ0eXAiOi...<redacted> (valid, expires in 54m)
```

### 2. Inspect the folder tree

Check how many folders, files, and bytes are in the target folder before downloading:

```bash
$ sharelift inspect --curl-file curl.txt
Scanning https://contoso.sharepoint.com/sites/TeamSite/_api/v2.0/drives/b!exampleDriveId (root: 01EXAMPLEITEM)...
Folders : 4
Files   : 18
Total   : 142.6 MB
```

### 3. Sync to a local folder

Download the tree to `./course-archive` with 4 concurrent workers:

```bash
$ sharelift sync --dest ./course-archive --curl-file curl.txt --concurrency 4
Syncing 18 files (142.6 MB) -> ./course-archive
  [18/18] 142.6 MB / 142.6 MB | 18.4 MB/s | ETA 0s
Done: 18 downloaded, 0 skipped, 0 failed -> ./course-archive
```

Once finished, delete `curl.txt` so no short-lived browser credential remains on disk.

---

## Security & Privacy

- **Tokens are never saved to disk** by `sharelift` and are never printed in full to stdout or stderr.
- **Short-lived credentials**: Browser `_api/v2.0` tokens typically expire after ~1 hour. If a long transfer hits `401` errors, grab a fresh cURL from DevTools and re-run `sharelift sync`—existing files with matching sizes are skipped automatically.
- **Authorized use only**: `sharelift` is intended strictly for backing up or migrating your own authorized SharePoint / OneDrive data.

---

## License

MIT License — see [LICENSE](LICENSE) for details.
