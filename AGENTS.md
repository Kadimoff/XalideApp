# Repository Guidelines

## Project Structure & Module Organization

This is a Python/PySide6 desktop app for importing `Ofislər.xlsx` into a local SQLite ledger.

- `main.py` is the application entry point and calls `app.ui.run()`.
- `app/ui.py` contains the PySide6 interface, table editing, import/export actions, and dashboard views.
- `app/database.py` owns SQLite connection setup, schema creation, ledger queries, balance recomputation, and backups.
- `app/excel_importer.py` parses workbook XML and maps sheets into parties, ledger entries, reports, and notes.
- `app/excel_exporter.py` writes exported `.xlsx` files into `exports/`.
- `smoke_test.py` is the current verification script.
- `eoffice.db*`, `smoke_test.db*`, `backups/`, and `exports/` are runtime/generated data. Avoid committing generated database or export files unless explicitly required.

## Build, Test, and Development Commands

Create a virtual environment before installing dependencies:

```bash
python3 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
```

Run the desktop app:

```bash
python3 main.py
```

Run the smoke check:

```bash
python3 smoke_test.py
```

The smoke test creates `smoke_test.db`, imports `Ofislər.xlsx`, verifies representative ledger balances, and prints import totals.

## Coding Style & Naming Conventions

Use Python 3.11+ style with type hints where they clarify data flow. Follow the existing module style: 4-space indentation, `snake_case` functions and variables, `UPPER_CASE` constants, and dataclasses for small structured records such as `Template` and `ImportResult`. Keep UI code in `app/ui.py`; keep database mutations and SQL helpers in `app/database.py`. Prefer `pathlib.Path` for filesystem paths and parameterized SQL for database access.

## Testing Guidelines

Use `python3 smoke_test.py` before handing off changes that affect importing, schema setup, balance calculations, or workbook export. Add focused tests or assertions near the affected workflow when changing parser rules or financial calculations. Name new test files with a `test_*.py` pattern if a formal test runner is introduced later.

## Commit & Pull Request Guidelines

This directory has no local Git history, so no existing commit convention is available. Use short imperative commit messages such as `Fix balance recomputation for daily reports` or `Add export filter for selected party`. Pull requests should describe the user-visible change, list verification commands run, note any database or workbook migration impact, and include screenshots for UI changes.

## Security & Configuration Tips

Treat `Ofislər.xlsx`, SQLite databases, backups, and exported workbooks as sensitive business data. Do not log full customer ledgers or share generated files outside the repository workflow. Back up `eoffice.db` before schema or importer changes.

## Current Codex Handoff — 2026-06-06

This section is intentionally short and practical so a fresh Codex session can continue without needing prior chat history.

### Product Goal

The app must behave like the Excel templates in `/home/k4/Downloads/jj`: import office/customer ledger data, separate Ofis and Rayon customers in the same SQLite database, calculate dimensions and debt correctly, and show each customer's real summary: total purchases/sales, total payments, and current debt.

### Current Architecture State

- Multi-company/workspace support is already partly implemented.
- `app/database.py` defines:
  - `OFFICE_COMPANY_ID = 1`
  - `REGION_COMPANY_ID = 2`
  - `COMPANIES` metadata
- `parties.company_id` separates Ofis and Rayon data.
- Party code uniqueness must be per company: `(company_id, code)`, not global `code`.
- `init_db()` now includes migration/repair logic for old databases.
- A previous migration bug left foreign keys referencing `parties_old`; this is repaired by `_repair_parties_old_fk_references(con)`.
- Do not remove the repair functions; they protect the real `eoffice.db`.

### Recently Fixed / Verified

- `no such column: company_id` during startup was fixed by moving company indexes after migration.
- SQLite `ALTER TABLE` migration uses `INTEGER DEFAULT 1` for old DB compatibility instead of adding `NOT NULL REFERENCES` directly.
- Broken `REFERENCES "parties_old"(id)` in child tables is repaired automatically.
- `_rebuild_parties_without_global_code_unique()` must only rebuild when there is a true single-column global unique index on `code`; it must not treat `(company_id, code)` as bad.
- Verified commands already passed:
  - `python3 -m py_compile main.py app/ui.py app/database.py app/excel_importer.py app/excel_exporter.py smoke_test.py`
  - `python3 smoke_test.py`
  - app startup under `QT_QPA_PLATFORM=offscreen` showed no database traceback; timeout exit is expected because the GUI keeps running.

### Active Tasks To Continue

1. Finish template simplification.
   - New-party template choices should only be:
     - `purchase` / Alış
     - `mixed` / Alış + Satış
     - `sale` / Satış
   - `Afiq Taleh` must not appear as a separate selectable template.
   - Imported Afiq Taleh data should map to `sale` behavior unless a test proves another flow is required.

2. Fix the ledger formula end-to-end.
   - Excel logic required by the user:
     - `KVm = En * Uzunluq * Say`
     - `Məbləğ = KVm * Qiymət`
   - UI ledger columns currently include En, Uzunluq, Say, Kvm, Qiymət, Məbləğ-like fields.
   - When user edits En, Uzunluq, Say, Qiymət, or direction fields in `ledger_table`, the row should recalculate immediately and persist through `update_ledger_cell()` / database recompute logic.
   - Be careful to preserve direction: purchase/payment should not silently become sale/debt.

3. Finish customer detail summary cards.
   - In customer detail page, show clear totals such as:
     - Yekun alış / total received goods or purchases
     - Yekun ödəniş / total paid
     - Cari borc / remaining debt
   - Values must come from the same balance logic as reports, not separate ad-hoc UI math.

4. Finish Rayon workspace UI.
   - Sidebar has a `Rayonlar` button and `MainWindow(company_id=REGION_COMPANY_ID)` opens a second parallel window.
   - Ensure all customer searches, dashboard stats, ledger edits, imports, and balance recomputes use the active `self.company_id`.
   - Ofis and Rayon must stay isolated in UI queries while combined reports can intentionally join them.

5. Match Excel-style report and invoice export.
   - `app/excel_exporter.py` currently writes generic styled OOXML.
   - Update qaimə/invoice and reports to match the sample Excel files under `/home/k4/Downloads/jj` as closely as practical.
   - Required report formula:
     - `Qalıq = Ofis borcu + Rayon borcu - Ödəniş`
   - Do not introduce openpyxl unless intentionally changing the dependency stack; current exporter is handcrafted OOXML.

### Files To Inspect First

- `app/database.py`
  - `TEMPLATES`
  - `_recompute_ledger_entry`
  - `update_ledger_cell`
  - `recompute_balances`
  - `party_detail`
  - `combined_daily_report_rows`
  - migration helpers near `init_db()`
- `app/ui.py`
  - `MainWindow.__init__`
  - `_customer_detail_page`
  - `_set_customer_summary_cards`
  - `ledger_cell_changed`
  - `load_selected_party`
  - `open_region_window`
  - `NewPartyDialog`
- `app/excel_importer.py`
  - sheet-to-template mapping, especially `Afiq Taleh`
- `app/excel_exporter.py`
  - `export_report_table`
  - `export_workbook`
  - `export_styled_workbook`
- `smoke_test.py`
  - add/keep regression coverage for company separation and formula behavior.

### Verification Before Hand-off

Run these before saying the task is done:

```bash
python3 -m py_compile main.py app/ui.py app/database.py app/excel_importer.py app/excel_exporter.py smoke_test.py
python3 smoke_test.py
```

For GUI startup sanity without manually opening the app:

```bash
timeout 6s env QT_QPA_PLATFORM=offscreen python3 main.py
```

`exit_code=124` from the timeout command is acceptable if there is no Python traceback; the GUI process simply stays open until killed by timeout.
