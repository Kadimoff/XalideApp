# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Commands

```bash
# Setup
python3 -m venv .venv && source .venv/bin/activate
pip install -r requirements.txt

# Run the app
python3 main.py

# Smoke test (verifies importer, schema, balance recomputation)
python3 smoke_test.py

# Syntax check
python3 -m py_compile main.py smoke_test.py app/*.py
```

**Windows build** — simplest: double-click `BUILD.bat` on a Windows machine. It finds Python, creates `.venv`, installs deps, runs PyInstaller, then Inno Setup → `Release\Setup.exe`.

PowerShell alternative:
```powershell
Set-ExecutionPolicy -Scope Process Bypass -Force
.\packaging\windows\build_installer.ps1   # PyInstaller + Inno Setup → Release\Setup.exe
.\packaging\windows\make_1zip.ps1         # Release\ → 1.zip
```

## Architecture

`main.py` → `app.ui.run()` is the only entry point.

**Module responsibilities:**
- `app/paths.py` — platform-aware path resolution. On Windows/frozen: `%LOCALAPPDATA%\EOffice`. In dev: `cwd`. Resource lookup walks `_MEIPASS` → `cwd` → `project_root`.
- `app/database.py` — all SQLite logic: schema (`init_db`), CRUD, `recompute_balances`, `update_ledger_cell`, `update_party_cell`. WAL mode, foreign keys on. Every write that touches amounts must call `recompute_balances` at the end.
- `app/excel_importer.py` — reads `Ofislər.xlsx` as a zip (no openpyxl). Sheet dispatch: `TOTAL` → parties seed, `Elman`/`Prometal` → purchase ledger, `Afiq Taleh`/`Cavid Ofis` → sale ledger, `Günlük hesabat əsas` → daily reports. Deduplication via `source_hash` (SHA-1 of sheet+row+cell values).
- `app/excel_exporter.py` — `export_styled_workbook` writes hand-crafted OOXML (no openpyxl) with embedded `styles.xml` (6 cell formats: header, alt-row, number, bold-total). `save_template` copies `Ofislər.xlsx` via `resource_path()`.
- `app/ui.py` — all PySide6 code: tables, import/export actions, dashboard views.

**Party templates** (`TEMPLATES` dict in `database.py`):
- `purchase` / `purchase_serial` — Elman/Prometal style; has width/length/area dimensions
- `sale` — standard customer sheet
- `mixed` — Cavid Ofis (both directions)
- `afiq_sale` — Afiq Taleh; special flow where `new_debt` must equal `daily_reports.office_debt`

**Balance flow:**
`ledger_entries.(amount_in, amount_out)` → `recompute_balances()` → `total_balances` + `daily_reports`. `new_debt = SUM(amount_out) - SUM(amount_in)`. `total = new_debt + old_debt`.

**`_recompute_ledger_entry`** recalculates `amount_in`/`amount_out` from dimensions (width × length × quantity × price) when any of those fields are edited. It also falls back to a prior matching description's width if width is 0.

## UI performance patterns

**Targeted refresh after ledger edits:** `ledger_cell_changed` and row add/delete call `_refresh_after_ledger_edit()` instead of `refresh_all()`. This updates only the 4 stat cards from `party_detail()` and sets `_pending_full_refresh = True`. Full reload of other pages happens lazily in `show_page()` when the user actually navigates there.

**Search debounce:** `_search_timer`, `_debt_search_timer`, `_product_search_timer` are 300 ms `QTimer(singleShot=True)` — `textChanged` restarts the timer, actual load fires on timeout.

**Undo stack:** `_undo_stack: list[tuple[int, str, str]]` holds `(entry_id, field, old_value)` for the last 50 ledger cell edits. `Ctrl+Z` pops and re-applies via `update_ledger_cell`.

## UI component conventions

**`SheetTable`** (subclass of `QTableWidget`):
- Sets `_delete_row_callback` on the instance to wire Delete/Backspace key → DB row deletion.
- `_fill_today_if_empty_date()` auto-fills date cells with today's date.
- Used for every data table in the app.

**`enable_table_context_menu(table, add_cb, delete_cb)`** — module-level function wired to all three main tables (party, ledger, product). Shows a `Qt.Popup` `QFrame` with a yellow Add button and a red Delete button.

**`HeaderInsertController`** — event-filter on table horizontal header. Single click → inline rename via `QLineEdit`; double click → `ColumnFilterDialog` (text/number/date filter).

**`PARTY_EDIT_COLUMNS`** dict maps column index → DB field for in-table edits. Column 2 is a `setCellWidget` Bax button (not editable); columns are shifted accordingly: `{1: "code", 3: "name", 4: "template_key", 6: "old_debt"}`.

## Audit log

`add_audit_log(con, party_id, message)` writes to `history_notes` with `source_sheet='audit'` and a microsecond-unique `source_cell`. These rows are immutable (unique index on `(source_cell, note)` prevents rewrites). `_load_notes()` renders them with a green background and "Audit" type label. `_audit_ledger_change()` generates human-readable messages for field edits and row deletions and calls `add_audit_log` after every `delete_ledger_entries` call.

## Settings page

PIN is hardcoded as `"2099"`. `_pin_ok()` prompts with `QInputDialog` and rejects if wrong. The three actions behind the PIN: `backup_db()`, restore from file (copies selected `.db` over `DB_PATH`), and `clear_all_data()` (DELETE on all 7 tables).

## Database schema key points

- `parties.code` is `#N` format (auto-incremented). Unique constraint; upserted on import.
- `ledger_entries.source_hash` unique — prevents duplicate imports.
- `history_notes` has a unique index on `(source_cell, note)` — deduped at schema init; also used for audit rows.
- `products` table is auto-populated from `description` field when ledger entries are edited.
- `delete_parties(con, ids)` cascades all child rows before deleting from `parties`.
- `delete_products(con, ids)` hard-deletes from `products`.
- `clear_all_data(con)` runs `DELETE FROM` on all 7 tables in dependency order.

## Testing

Run `python3 smoke_test.py` before any changes to the importer, database schema, or balance logic. It asserts `Afiq Taleh` template, `new_debt == office_debt` invariant, and `entries > 1000`.

Back up `eoffice.db` before schema changes: `backup_db()` in `database.py` handles this programmatically.
