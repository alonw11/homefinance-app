"""Bridge between the phone web app and the desktop app's own logic.

The web app runs this file in the browser with Pyodide. It loads the real
`app.py` from the repository, so every write to the workbook goes through the
same WorkbookManager code the desktop GUI uses (same formula chains, same row
insertion, same year blocks, same styles kept by openpyxl).

The desktop-only libraries (customtkinter, matplotlib, pandas, bidi) are not
needed for that logic, so they are replaced with small stand-ins before
`app.py` is imported. Each public function returns a JSON string.
"""

from __future__ import annotations

import json
import sys
import types
from datetime import datetime

WORK_PATH = "/work/HomeFinanceExcel.xlsx"

_app = None
_manager = None


# ---------------------------------------------------------------------------
# Stand-ins for desktop-only modules
# ---------------------------------------------------------------------------

class _Dummy:
    def __init__(self, *args, **kwargs):
        pass

    def __call__(self, *args, **kwargs):
        return _Dummy()

    def __getattr__(self, name):
        if name.startswith("__"):
            raise AttributeError(name)
        return _Dummy()


class _StubModule(types.ModuleType):
    def __getattr__(self, name):
        if name.startswith("__"):
            raise AttributeError(name)
        return type(name, (_Dummy,), {})


class _PandasHead:
    def __init__(self, rows: int):
        self.shape = (rows, 0)


def _pandas_read_excel(path, sheet_name=0, header=None, nrows=None, engine=None, **kwargs):
    from openpyxl import load_workbook

    workbook = load_workbook(path, read_only=True)
    ws = workbook.worksheets[sheet_name] if isinstance(sheet_name, int) else workbook[sheet_name]
    rows = min(ws.max_row or 0, nrows or ws.max_row or 0)
    workbook.close()
    return _PandasHead(rows)


def _install_stubs():
    for name in (
        "customtkinter",
        "CTkMessagebox",
        "matplotlib",
        "matplotlib.backends",
        "matplotlib.backends.backend_tkagg",
        "matplotlib.figure",
        "bidi",
        "bidi.algorithm",
    ):
        sys.modules.setdefault(name, _StubModule(name))
    if "pandas" not in sys.modules:
        pandas = types.ModuleType("pandas")
        pandas.read_excel = _pandas_read_excel
        sys.modules["pandas"] = pandas


def load_app_source(source: str):
    """Import the desktop app.py (given as text) as module `hf_desktop_app`."""
    global _app
    _install_stubs()
    module = types.ModuleType("hf_desktop_app")
    module.__file__ = "/work/app.py"
    sys.modules["hf_desktop_app"] = module
    exec(compile(source, "app.py", "exec"), module.__dict__)
    _app = module
    return json.dumps({"ok": True})


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _ok(**payload):
    payload["ok"] = True
    return json.dumps(payload, ensure_ascii=False)


def _fail(message: str, title: str = "Error", icon: str = "cancel"):
    return json.dumps({"ok": False, "title": title, "message": message, "icon": icon}, ensure_ascii=False)


def _category_of(row: int) -> str:
    return next((c.name for c in _manager.schema.categories if row in c.item_rows), "Unknown")


def open_workbook():
    global _manager
    _manager = _app.WorkbookManager(WORK_PATH)
    return state()


def state():
    schema = _manager.schema
    years = sorted(schema.year_blocks)
    today = datetime.now()
    categories = []
    for category in schema.categories:
        categories.append({
            "name": category.name,
            "items": [{"row": row, "label": _manager.row_label(row)} for row in category.item_rows],
        })
    return _ok(
        sheet=schema.sheet_name,
        years=years,
        year_choices=list(range(min(years) - 1, max(years) + 4)),
        default_year=today.year if today.year in schema.year_blocks else max(years),
        default_month=_app.now_month_name(),
        months=_app.ENGLISH_MONTHS,
        categories=categories,
        chart_rows=[{"row": info.row, "label": info.label, "kind": info.kind} for info in schema.rows],
        main_descriptions=[[title, description] for title, description in _manager.get_main_descriptions()],
        klali_notes=_manager.get_klali_notes(),
        undo_count=len(_manager.undo_stack),
    )


# ---------------------------------------------------------------------------
# Actions (each mirrors the matching GUI handler in app.py)
# ---------------------------------------------------------------------------

def ensure_year(year: int):
    """WelcomeFrame.open_entry / open_chart -> app.ensure_year_ready."""
    year = int(year)
    existed = year in _manager.schema.year_blocks
    try:
        _manager.ensure_year(year)
    except Exception as exc:
        return _fail(str(exc), "Excel error")
    return _ok(changed=not existed, commit=f"Phone: add year {year}")


def confirm(row: int, year: int, month: str, amount_text: str):
    """EntryFrame.confirm."""
    if row is None:
        return _fail("Select an item before confirming.", "Missing selection", "warning")
    row = int(row)
    year = int(year)
    try:
        amount = _app.validate_amount(str(amount_text))
    except ValueError:
        return _fail("Enter a numeric amount only.", "Invalid amount")

    try:
        row_label = _manager.row_label(row)
        category_name = _category_of(row)
        formatted_details = (
            f"Category: {category_name}\n"
            f"Item: {row_label}\n"
            f"Amount: {_app.format_amount(amount)}"
        )
        _manager._push_undo(action_details=formatted_details)
        block = _manager.ensure_year(year)
        month_col = _manager._month_col(block, month)
        ws = _manager.workbook[_manager.schema.sheet_name]
        _manager._append_amount_to_cell(ws, row, month_col, amount)
        _manager._recalc_flags()
        _manager.save()
        _manager.reload()
    except Exception as exc:
        return _fail(str(exc))

    return _ok(
        title="Success",
        message=f"Added:\n{formatted_details}",
        status=f"Updated: {row_label} +{_app.format_amount(amount)}",
        commit=f"Phone: {row_label} +{_app.format_amount(amount)} ({month} {year})",
    )


def add_klali(row: int, year: int, month: str, amount_text: str, note: str):
    """EntryFrame.open_klali_dialog -> submit_kl."""
    if row is None:
        return _fail("The general category row is not selected.", "Missing target", "warning")
    row = int(row)
    year = int(year)
    try:
        amount = _app.validate_amount(str(amount_text))
    except ValueError:
        return _fail("Enter a positive numeric amount in the main amount field.", "Invalid amount")
    note = (note or "").strip()
    try:
        _manager.append_amount(row, amount, year, month)
        _manager.add_klali_entry(year, month, amount, note)
    except Exception as exc:
        return _fail(str(exc))
    label = _manager.row_label(row)
    return _ok(
        title="Saved",
        message="Entry added to row 20 and to sheet כללי",
        status=f"Updated: {label} +{_app.format_amount(amount)}",
        commit=f"Phone: {label} +{_app.format_amount(amount)} ({month} {year}) {note}".strip(),
    )


def undo():
    """EntryFrame.undo."""
    if not _manager.undo_stack:
        return _fail("There is no previous action to restore.", "Nothing to undo", "info")
    try:
        details = _manager.undo() or "previous action"
    except Exception as exc:
        return _fail(str(exc))
    return _ok(
        title="Undone",
        message=f"Undone:\n{details}",
        status="Last entry undone",
        commit="Phone: undo " + details.replace("\n", " | "),
    )


def create_item(category_name: str, item_name: str):
    """EntryFrame.create_item."""
    item_name = (item_name or "").strip()
    category_name = (category_name or "").strip()
    if not item_name:
        return _fail("Enter a name for the new item.", "Missing name", "warning")
    if not category_name:
        return _fail("Choose a parent category.", "Missing category", "warning")
    try:
        _manager.insert_item(category_name, item_name)
    except Exception as exc:
        return _fail(str(exc))
    return _ok(
        title="Success",
        message="The new item was added to the workbook and the grid.",
        status=f"New item added: {item_name}",
        commit=f"Phone: new item {item_name} in {category_name}",
    )


def chart(row: int, year: int):
    """ChartFrame._render_current (data only; the browser draws the bars)."""
    row = int(row)
    year = int(year)
    values = _manager.row_values_for_year(row, year)
    current_values = [value for value in values if value is not None]
    current_average = sum(current_values) / len(current_values) if current_values else 0
    previous_average = _manager.previous_year_average(row, year) or 0
    earlier_years = [candidate for candidate in _manager.schema.year_blocks if candidate < year]
    return _ok(
        label=_manager.row_label(row),
        values=[0 if value is None else value for value in values],
        current_average=current_average,
        previous_average=previous_average,
        previous_year=max(earlier_years) if earlier_years else None,
    )


def best_chart_index(year: int):
    """ChartFrame._best_start_index."""
    year = int(year)
    for index, info in enumerate(_manager.schema.rows):
        values = _manager.row_values_for_year(info.row, year)
        if any(value not in (None, 0) for value in values):
            return _ok(index=index)
    return _ok(index=0)


def hidden_data():
    """HiddenManagerFrame._load_data."""
    hidden_rows = {row_number for row_number, _ in _manager.hidden_categories()}
    ws = _manager.workbook[_manager.schema.sheet_name]
    visible, hidden = [], []
    for row in range(3, ws.max_row + 1):
        label = _app.normalize_text(ws.cell(row, 2).value) or _app.normalize_text(ws.cell(row, 1).value)
        if not label or row in _app.SUMMARIES_TO_SKIP:
            continue
        (hidden if row in hidden_rows else visible).append([row, label])
    return _ok(visible=visible, hidden=hidden)


def save_hidden(rows_json: str):
    """HiddenManagerFrame.save_changes."""
    try:
        rows = json.loads(rows_json)
        entries = [(int(row), str(label)) for row, label in sorted(rows, key=lambda item: int(item[0]))]
        _manager.save_hidden_categories(entries)
    except Exception as exc:
        return _fail(str(exc))
    return _ok(
        title="Success",
        message="Hidden rows updated successfully.",
        status="Hidden rows updated",
        commit="Phone: update hidden rows",
    )


# ---------------------------------------------------------------------------
# Helpers for re-applying changes that were made on the phone but not saved
# to GitHub yet (they are replayed on the newest file from GitHub).
# ---------------------------------------------------------------------------

def label_of(row):
    """The label of a row, or "" when the row is out of range."""
    try:
        return _manager.row_label(int(row)) or ""
    except Exception:
        return ""


def find_row(label: str):
    """The row whose label is `label`, so a change can follow its item if rows moved."""
    label = (label or "").strip()
    if not label:
        return _ok(row=None)
    for info in _manager.schema.rows:
        if (_manager.row_label(info.row) or "").strip() == label:
            return _ok(row=info.row)
    for category in _manager.schema.categories:
        for row in category.item_rows:
            if (_manager.row_label(row) or "").strip() == label:
                return _ok(row=row)
    return _ok(row=None)
