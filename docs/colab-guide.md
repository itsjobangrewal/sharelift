# Migrating SharePoint / OneDrive to Google Drive via Google Colab

Using **Google Colab** is one of the fastest ways to move large folders from SharePoint or OneDrive for Business directly into your Google Drive—without filling up your local disk or relying on your home upload speed.

> [!NOTE]
> Only use `sharelift` on SharePoint / OneDrive data that you are authorized to access. Access tokens are short-lived and kept in memory only.

---

## Step 1: Grab Your `_api/v2.0` cURL from Browser DevTools

1. Open your SharePoint or OneDrive for Business folder in Chrome, Edge, or Firefox.
2. Open **Developer Tools** (`F12` or `Ctrl+Shift+I` / `Cmd+Option+I`) and switch to the **Network** tab.
3. Filter by `_api/v2.0` (or `children`).
4. Click into the folder you want to migrate (or refresh the page) so a request to `_api/v2.0/drives/.../items/...` appears.
5. Right-click that request -> **Copy** -> **Copy as cURL (bash)** (or **Copy as cURL (cmd)** on Windows).

---

## Step 2: Mount Google Drive in Colab

Open a new [Google Colab](https://colab.research.google.com/) notebook and run:

```python
from google.colab import drive
drive.mount("/content/drive")
```

Authorize access when prompted. Your Google Drive will be available under `/content/drive/MyDrive/`.

---

## Step 3: Install `sharelift`

In the next cell, install `sharelift`:

```bash
!pip install -q sharelift
```

*(If installing from a git checkout or local repo, use `!pip install -q git+https://github.com/itsjobangrewal/sharelift.git`.)*

---

## Step 4: Inspect Your cURL and Folder Tree

Paste your copied cURL into a Python variable using `getpass` (so the token is not saved in notebook cell outputs!) or a temporary variable you clear afterward:

```python
import getpass
from sharelift import parse_curl_or_url, SharePointV2Client, inspect_tree

raw_curl = getpass.getpass("Paste cURL (input hidden): ")
target = parse_curl_or_url(raw_curl)
print(target)  # Token is automatically redacted in repr()
```

Now inspect the folder tree before downloading:

```python
client = SharePointV2Client(target.drive_base, target.token)
summary = inspect_tree(client, root_item_id=target.item_id)
print(summary)
```

---

## Step 5: Sync Directly to Google Drive

Run `sync_tree` targeting a folder inside `/content/drive/MyDrive/`:

```python
from sharelift import sync_tree

dest = "/content/drive/MyDrive/SharePoint-Backup"

stats = sync_tree(
    client,
    dest_dir=dest,
    root_item_id=target.item_id,
    concurrency=8,
    failed_manifest="/content/failed.json",
)
print(stats)
```

### Tips for Large Transfers

- **Resumable by default**: If your Colab runtime disconnects or your token expires mid-transfer, simply grab a fresh cURL from DevTools and re-run `sync_tree` with the same `dest`. Files already present with matching byte sizes are automatically skipped.
- **Token expiry**: SharePoint `_api/v2.0` access tokens typically expire after ~1 hour. If you see `401` errors in `stats.failures` or `/content/failed.json`, grab a fresh cURL and re-run.
- **Clean up**: Clear `raw_curl` / `target` variables or restart the runtime when finished so nothing remains in notebook memory.
