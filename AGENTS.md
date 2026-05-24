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
