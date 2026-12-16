# HomeFinance phone app

A phone web app with the same screens as the desktop GUI (`app.py`):
Welcome (month/year, workspace status), Data Entry (items, amount, undo,
create new item, the `כללי` dialog), Charts & Analytics and Manage Hidden Rows.
It installs to the phone's home screen (PWA) and costs nothing to run.

## How it works

- The page loads the Python engine (Pyodide) in the browser.
- `bridge.py` downloads this repository's real `app.py` and runs its
  `WorkbookManager`, so every change is written by exactly the same code as the
  desktop app (formula chains such as `=35+12`, row insertion, new year blocks,
  styles kept by openpyxl). Desktop-only libraries are replaced with stand-ins.
- After each change the page commits `HomeFinanceExcel.xlsx` back to GitHub
  through the GitHub API ("Phone: סופר +12.5 (December 2026)").
- If the file changed in GitHub in the meantime, the page reloads the latest
  version and applies the change again, so nothing is overwritten.
- `vendor/` holds the openpyxl wheels so the app does not depend on PyPI.

## Token

The page needs a fine-grained GitHub token with access to this repository only
and the permission **Contents: Read and write**. It is entered once in the app's
Settings and stored only in that phone's browser storage. It is sent only to
`api.github.com`. To revoke it, delete it at GitHub → Settings → Developer
settings → Fine-grained tokens.

## Hosting

The folder is static files only (no data). Host it on any static host, for
example GitHub Pages from a separate public repository that contains just this
folder. The data stays in the private repository.

## Using the desktop app as well

Both apps edit the same file. Before using the desktop app run `git pull`, and
after it commit and push, so the phone sees the changes.
