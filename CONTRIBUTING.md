# Contributing to sharelift

Thank you for your interest in contributing to **sharelift**!

## Development Setup

1. Fork and clone the repository:

   ```bash
   git clone https://github.com/<your-username>/sharelift.git
   cd sharelift
   ```

2. Create a virtual environment and install `sharelift` in editable mode with dev dependencies:

   ```bash
   python -m venv .venv
   # On Linux / macOS:
   source .venv/bin/activate
   # On Windows PowerShell:
   .venv\Scripts\Activate.ps1

   pip install -e ".[dev]"
   ```

## Code Quality & Testing

Before opening a pull request, please ensure linting and tests pass:

```bash
ruff check src tests
pytest -v
```

### Guidelines

- **Python compatibility**: Support Python 3.10+.
- **No secrets or personal URLs**: Never commit real access tokens, tenant IDs, drive IDs, or personal SharePoint URLs—even in tests or examples. Use clearly synthetic placeholders (e.g., `contoso.sharepoint.com`, `example-drive-id`, `eyJ...`).
- **Token safety**: Never print or log raw `access_token` values to stdout, stderr, or disk. Always pass tokens through `redact_token()` when displaying diagnostics.
- **Tests**: Add unit tests in `tests/` for any new behavior or bug fix, using mocked HTTP responses or a local `http.server`.

## Submitting a Pull Request

1. Create a feature branch (`git checkout -b feat/my-change`).
2. Make focused, well-tested changes.
3. Run `ruff check src tests` and `pytest -v`.
4. Open a pull request describing what changed and why.
