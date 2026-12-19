"""sharelift: Lift files out of OAuth-locked SharePoint / OneDrive for Business."""

from importlib.metadata import PackageNotFoundError
from importlib.metadata import version as _pkg_version

from sharelift.client import SharePointV2Client
from sharelift.curl_parser import CurlTarget, parse_curl_or_url, redact_token
from sharelift.sync import (
    SyncStats,
    build_tree,
    inspect_tree,
    parse_size,
    retry_failed,
    sync_tree,
)

try:
    __version__ = _pkg_version("sharelift")
except PackageNotFoundError:  # pragma: no cover
    __version__ = "0.0.0+unknown"

__all__ = [
    "__version__",
    "CurlTarget",
    "SharePointV2Client",
    "SyncStats",
    "build_tree",
    "inspect_tree",
    "parse_curl_or_url",
    "parse_size",
    "redact_token",
    "retry_failed",
    "sync_tree",
]
