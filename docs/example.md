# End-to-end example

This walkthrough shows a complete `sharelift` run: verify a copied SharePoint
cURL command, inspect the folder, preview the transfer, sync it, and check the
result. Every tenant, drive, item, file, and token below is fictional. Your
counts, sizes, paths, transfer speeds, and elapsed times will differ.

## Before you start

Install `sharelift`:

```bash
pip install git+https://github.com/itsjobangrewal/sharelift.git
```

Open the SharePoint or OneDrive for Business folder you want to copy, open your
browser's developer tools, and copy an `_api/v2.0` request as cURL from the
Network tab. Save that command temporarily as `curl.txt` in the directory where
you will run `sharelift`.

> Treat `curl.txt` like a password. It contains a short-lived access token.
> Do not commit it, share it, or paste it into an issue. Delete it when you are
> finished.

For this example, imagine the copied request points at a folder containing:

```text
TeamSite/
├── Documents/
│   ├── budget.xlsx
│   └── quarterly-report.pdf
├── Photos/
│   ├── team-photo-01.jpg
│   └── team-photo-02.jpg
└── README.txt
```

## 1. Verify the cURL command

First confirm that `sharelift` can parse the request and that the token has not
expired. The token is redacted in the output:

```bash
sharelift parse-curl --file curl.txt
```

Representative output:

```text
drive_base: https://contoso.sharepoint.com/sites/TeamSite/_api/v2.0/drives/b!exampleDriveId
item_id:    01EXAMPLEITEM
token:      eyJh...tail
expiry:     valid (expires 2026-12-19 16:30:00 UTC, in 3540s)
```

If the expiry says the token has expired, return to the browser, refresh the
folder, and copy a fresh `_api/v2.0` request before continuing.

## 2. Inspect the folder

Walk the tree without downloading anything:

```bash
sharelift inspect --curl-file curl.txt
```

Representative output:

```text
drive_base:   https://contoso.sharepoint.com/sites/TeamSite/_api/v2.0/drives/b!exampleDriveId
root_id:      01EXAMPLEITEM
files:        5
folders:      2
total_size:   0.0011 GB (1187000 bytes)
```

Use `tree` when you want to see which top-level folders account for most of the
transfer:

```bash
sharelift tree --curl-file curl.txt --depth 2 --top 15
```

Representative output:

```text
Folder    |   Files |  Size (GB) |          Bytes
-------------------------------------------------
Photos    |       2 |     0.0008 |         900000
Documents |       2 |     0.0003 |         275000
/         |       1 |     0.0000 |          12000
-------------------------------------------------
Total: 5 files, 0.0011 GB (1187000 bytes)
```

## 3. Preview the sync

Run a dry run before a real transfer. This lists the files that match your
filters but does not create the destination or download file contents:

```bash
sharelift sync \
  --dest ./my-backup \
  --curl-file curl.txt \
  --dry-run
```

Representative output:

```text
[dry_run] README.txt
[dry_run] Documents/quarterly-report.pdf
[dry_run] Documents/budget.xlsx
[dry_run] Photos/team-photo-01.jpg
[dry_run] Photos/team-photo-02.jpg
Dry run complete: 0 transferred, 0 skipped, 0 failed (total 5 files, 0 bytes in 0.00s)
```

Check the paths carefully. If files are missing, adjust filters such as
`--include`, `--exclude`, `--min-size`, `--max-size`, or `--skip-onenote`, then
repeat the dry run.

## 4. Sync the files

When the preview looks right, run the same command without `--dry-run`. Adding
`--failed-manifest failed.json` records any failures so they can be retried
later without walking the whole tree again:

```bash
sharelift sync \
  --dest ./my-backup \
  --curl-file curl.txt \
  --concurrency 4 \
  --failed-manifest failed.json
```

Representative output:

```text
[transferred] README.txt | 0.000/0.001 GB | 1.20 MB/s | ETA 0.9s
[transferred] Documents/quarterly-report.pdf | 0.000/0.001 GB | 20.02 MB/s | ETA 0.0s
[transferred] Documents/budget.xlsx | 0.000/0.001 GB | 19.97 MB/s | ETA 0.0s
[transferred] Photos/team-photo-02.jpg | 0.001/0.001 GB | 28.79 MB/s | ETA 0.0s
[transferred] Photos/team-photo-01.jpg | 0.001/0.001 GB | 46.68 MB/s | ETA 0.0s
Sync complete: 5 transferred, 0 skipped, 0 failed (total 5 files, 1187000 bytes in 0.03s)
```

Files may finish in a different order because downloads run concurrently.
`sharelift sync` exits with status `0` when every file succeeds or is skipped,
and status `1` if any file fails.

## 5. Check the result

The destination now mirrors the source folder:

```text
my-backup/
├── Documents/
│   ├── budget.xlsx
│   └── quarterly-report.pdf
├── Photos/
│   ├── team-photo-01.jpg
│   └── team-photo-02.jpg
└── README.txt
```

On a clean run, `failed.json` contains an empty list:

```json
[]
```

If some files failed, copy a fresh cURL command to `fresh_curl.txt` and retry
only those entries:

```bash
sharelift retry \
  --failed-manifest failed.json \
  --dest ./my-backup \
  --curl-file fresh_curl.txt \
  --out-manifest still_failed.json
```

Finally, delete `curl.txt` (and `fresh_curl.txt`, if you created one). Running
the sync again is safe: files already present with the expected size are
skipped, so an interrupted transfer can be resumed by repeating the sync with a
fresh token.
