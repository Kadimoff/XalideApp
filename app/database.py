from __future__ import annotations

import shutil
import sqlite3
import re
from contextlib import contextmanager
from dataclasses import dataclass
from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Iterable

from .paths import runtime_root


DB_PATH = runtime_root() / "eoffice.db"
BACKUP_RETENTION_DAYS = 30
OFFICE_COMPANY_ID = 1
REGION_COMPANY_ID = 2
DEFAULT_COMPANIES = {
    OFFICE_COMPANY_ID: ("Ofis müştəriləri", "office"),
    REGION_COMPANY_ID: ("Rayon müştəriləri", "region"),
}


def _normalize_date(value: str) -> str:
    text = value.strip()
    if not text:
        return datetime.now().date().isoformat()
    for fmt in ("%d.%m.%Y", "%d.%m.%y", "%Y-%m-%d"):
        try:
            return datetime.strptime(text, fmt).date().isoformat()
        except ValueError:
            continue
    raise ValueError("Tarix düzgün deyil. Format: 24.05.2026")


def _num_text(value: object) -> float | None:
    if value in (None, ""):
        return None
    text = str(value).strip().replace("\u00a0", " ").replace("_", "")
    if not text:
        return None
    compact = text.replace(" ", "")
    if re.fullmatch(r"[+-]?\d{1,3}(,\d{3})+(\.\d+)?", compact):
        compact = compact.replace(",", "")
    elif re.fullmatch(r"[+-]?\d{1,3}(\.\d{3})+(,\d+)?", compact):
        compact = compact.replace(".", "").replace(",", ".")
    else:
        compact = compact.replace(",", ".")
    try:
        return float(compact)
    except ValueError:
        return None


def _parse_user_number(value: str, error_message: str) -> float:
    parsed = _num_text(value or "")
    if parsed is None:
        raise ValueError(error_message)
    return parsed


def _parse_measure(value: object) -> tuple[float, float] | None:
    if value in (None, ""):
        return None
    parts = re.split(r"[xX*×]", str(value).strip())
    numbers = [_num_text(part) for part in parts]
    numbers = [number for number in numbers if number is not None]
    if len(numbers) < 2:
        return None
    return numbers[0], numbers[1]


def _auto_width_for_description(description: str | None) -> float | None:
    text = (description or "").strip().casefold()
    if not text:
        return None
    if text.startswith("d/l"):
        return 1.25
    if text.startswith("prof"):
        return 1.14
    if text.startswith("sayding mərmər"):
        return 0.3
    return None


def _default_width_for_description(con: sqlite3.Connection, description: str | None, entry_id: int) -> float | None:
    if not description:
        return None
    row = con.execute(
        """
        SELECT width
        FROM ledger_entries
        WHERE id != ?
          AND company_id=(SELECT company_id FROM ledger_entries WHERE id=?)
          AND lower(description)=lower(?)
          AND width IS NOT NULL
          AND width > 0
        ORDER BY entry_date DESC, id DESC
        LIMIT 1
        """,
        (entry_id, entry_id, description),
    ).fetchone()
    return float(row["width"]) if row else None


def _recompute_ledger_entry(con: sqlite3.Connection, entry_id: int) -> None:
    row = con.execute(
        """
        SELECT e.id, e.description, e.width, e.length, e.quantity_in, e.quantity_out, e.area, e.price,
               e.amount_in, e.amount_out, e.measure, e.source_sheet, p.template_key
        FROM ledger_entries e
        LEFT JOIN parties p ON p.id=e.party_id
        WHERE e.id=?
        """,
        (entry_id,),
    ).fetchone()
    if not row:
        return

    price = float(row["price"] or 0)
    width = float(row["width"] or 0)
    length = float(row["length"] or 0)
    quantity_in = float(row["quantity_in"] or 0)
    quantity_out = float(row["quantity_out"] or 0)
    area = float(row["area"] or 0)
    current_amount_in = float(row["amount_in"] or 0)
    current_amount_out = float(row["amount_out"] or 0)
    measure = _parse_measure(row["measure"])
    template_key = normalize_template_key(str(row["template_key"] or ""))
    source_sheet = str(row["source_sheet"] or "")
    purchase_like = template_key == "purchase" or source_sheet in {"Elman", "Prometal"}

    if width <= 0:
        width = _auto_width_for_description(row["description"]) or _default_width_for_description(con, row["description"], entry_id) or 0
    display_measure = row["measure"]
    if measure and not (width > 0 and length > 0):
        length = measure[0]
        measure_quantity = measure[1]
        if quantity_in <= 0 and quantity_out <= 0:
            quantity_out = measure_quantity
    if width > 0 and length > 0 and (quantity_in > 0 or quantity_out > 0):
        flow_quantity = quantity_in if quantity_in > 0 else quantity_out
        area = width * length * flow_quantity
        display_measure = f"{width:g}*{length:g}"

    if purchase_like:
        if area > 0 and price > 0:
            computed = area * price
            out_flow = quantity_out > 0 or (current_amount_out > 0 and quantity_in <= 0)
            in_flow = quantity_in > 0 or (current_amount_in > 0 and quantity_out <= 0)

            if out_flow and not in_flow:
                amount_in = current_amount_in
                amount_out = computed
            elif in_flow and not out_flow:
                amount_in = computed
                amount_out = current_amount_out
            else:
                # Qarışıq/naməlum axında mövcud üstün istiqaməti qoru.
                if current_amount_out > current_amount_in:
                    amount_in = current_amount_in
                    amount_out = computed
                else:
                    amount_in = computed
                    amount_out = current_amount_out
        else:
            amount_in = current_amount_in
            amount_out = current_amount_out
    elif area > 0 and price > 0:
        # Satış tipli qeydlərdə (xüsusən sahə ilə olanlarda) məbləğ istiqamətini
        # yanlış tərəfə keçirməmək üçün mövcud axına görə yenidən hesabla.
        out_flow = quantity_out > 0 or (current_amount_out > 0 and current_amount_in <= 0)
        in_flow = quantity_in > 0 or (current_amount_in > 0 and current_amount_out <= 0)

        if template_key in {"sale"} and not in_flow:
            out_flow = True

        if out_flow and not in_flow:
            amount_in = current_amount_in
            amount_out = area * price
        elif in_flow and not out_flow:
            amount_in = area * price
            amount_out = current_amount_out
        else:
            # Qarışıq axın olduqda əvvəlki istiqaməti qoru.
            if current_amount_out >= current_amount_in:
                amount_in = current_amount_in
                amount_out = area * price
            else:
                amount_in = area * price
                amount_out = current_amount_out
    else:
        amount_in = quantity_in * price if quantity_in > 0 else 0.0
        amount_out = quantity_out * price if quantity_out > 0 else 0.0

    con.execute(
        """
        UPDATE ledger_entries
        SET width=NULLIF(?, 0),
            length=NULLIF(?, 0),
            quantity_in=NULLIF(?, 0),
            quantity_out=NULLIF(?, 0),
            area=NULLIF(?, 0),
            measure=?,
            amount_in=?,
            amount_out=?
        WHERE id=?
        """,
        (width, length, quantity_in, quantity_out, area, display_measure, amount_in, amount_out, entry_id),
    )


@dataclass(frozen=True)
class Template:
    key: str
    name: str
    kind: str
    has_dimensions: bool = False
    has_serial: bool = False
    afiq_flow: bool = False


@dataclass(frozen=True)
class BackupInfo:
    path: Path
    name: str
    created_at: datetime
    size_bytes: int


TEMPLATES: dict[str, Template] = {
    "purchase": Template("purchase", "Alış", "purchase", has_dimensions=True),
    "sale": Template("sale", "Satış", "sale", has_dimensions=True),
    "mixed": Template("mixed", "Alış + Satış", "mixed", has_dimensions=True),
}
NEW_PARTY_TEMPLATE_KEYS = ("purchase", "mixed", "sale")
TEMPLATE_ALIASES = {
    "purchase_serial": "purchase",
    "afiq_sale": "sale",
}


def normalize_template_key(template_key: str | None) -> str:
    key = (template_key or "sale").strip()
    return TEMPLATE_ALIASES.get(key, key if key in TEMPLATES else "sale")


def connect(path: Path = DB_PATH) -> sqlite3.Connection:
    con = sqlite3.connect(path)
    con.row_factory = sqlite3.Row
    con.execute("PRAGMA journal_mode=WAL")
    con.execute("PRAGMA synchronous=NORMAL")
    con.execute("PRAGMA busy_timeout=5000")
    con.execute("PRAGMA foreign_keys=ON")
    return con


def _column_names(con: sqlite3.Connection, table: str) -> set[str]:
    return {row["name"] for row in con.execute(f"PRAGMA table_info({table})")}


def _add_column_if_missing(con: sqlite3.Connection, table: str, column: str, definition: str) -> None:
    if column not in _column_names(con, table):
        con.execute(f"ALTER TABLE {table} ADD COLUMN {column} {definition}")


def _ensure_default_companies(con: sqlite3.Connection) -> None:
    con.execute(
        """
        CREATE TABLE IF NOT EXISTS companies (
            id INTEGER PRIMARY KEY,
            name TEXT NOT NULL,
            kind TEXT NOT NULL,
            active INTEGER NOT NULL DEFAULT 1,
            created_at TEXT NOT NULL
        )
        """
    )
    now = datetime.now().isoformat(timespec="seconds")
    for company_id, (name, kind) in DEFAULT_COMPANIES.items():
        con.execute(
            """
            INSERT INTO companies(id, name, kind, active, created_at)
            VALUES (?, ?, ?, 1, ?)
            ON CONFLICT(id) DO UPDATE SET name=excluded.name, kind=excluded.kind, active=1
            """,
            (company_id, name, kind, now),
        )


def _rebuild_parties_without_global_code_unique(con: sqlite3.Connection) -> None:
    indexes = con.execute("PRAGMA index_list(parties)").fetchall()
    has_global_code_unique = False
    for index_row in indexes:
        if not index_row["unique"]:
            continue
        index_name = index_row["name"]
        index_cols = [col["name"] for col in con.execute(f"PRAGMA index_info({index_name})")]
        if index_cols == ["code"]:
            has_global_code_unique = True
            break
    if not has_global_code_unique:
        return
    con.execute("PRAGMA foreign_keys=OFF")
    con.execute("ALTER TABLE parties RENAME TO parties_old")
    con.execute(
        """
        CREATE TABLE parties (
            id INTEGER PRIMARY KEY,
            company_id INTEGER NOT NULL DEFAULT 1 REFERENCES companies(id),
            code TEXT,
            name TEXT NOT NULL,
            template_key TEXT NOT NULL,
            kind TEXT NOT NULL,
            opening_balance REAL NOT NULL DEFAULT 0,
            old_debt REAL NOT NULL DEFAULT 0,
            active INTEGER NOT NULL DEFAULT 1,
            note TEXT,
            created_at TEXT NOT NULL
        )
        """
    )
    old_cols = _column_names(con, "parties_old")
    company_expr = "COALESCE(company_id, 1)" if "company_id" in old_cols else "1"
    con.execute(
        f"""
        INSERT INTO parties(id, company_id, code, name, template_key, kind, opening_balance, old_debt, active, note, created_at)
        SELECT id, {company_expr}, code, name, template_key, kind, opening_balance, old_debt, active, note, created_at
        FROM parties_old
        """
    )
    con.execute("DROP TABLE parties_old")
    con.execute("PRAGMA foreign_keys=ON")


def _migrate_company_columns(con: sqlite3.Connection) -> None:
    _ensure_default_companies(con)
    if "parties" in {row["name"] for row in con.execute("SELECT name FROM sqlite_master WHERE type='table'")}:
        _rebuild_parties_without_global_code_unique(con)
    # SQLite cannot ALTER an existing table with a REFERENCES column that has a
    # non-NULL default. For old databases, add a plain column and keep FK rules
    # in the fresh CREATE TABLE schema above.
    _add_column_if_missing(con, "parties", "company_id", "INTEGER DEFAULT 1")
    _add_column_if_missing(con, "ledger_entries", "company_id", "INTEGER DEFAULT 1")
    _add_column_if_missing(con, "total_balances", "company_id", "INTEGER DEFAULT 1")
    _add_column_if_missing(con, "daily_reports", "company_id", "INTEGER DEFAULT 1")
    _add_column_if_missing(con, "history_notes", "company_id", "INTEGER DEFAULT 1")
    _add_column_if_missing(con, "products", "company_id", "INTEGER DEFAULT 1")
    con.execute("UPDATE parties SET company_id=1 WHERE company_id IS NULL")
    con.execute("UPDATE ledger_entries SET company_id=COALESCE((SELECT company_id FROM parties p WHERE p.id=ledger_entries.party_id), 1) WHERE company_id IS NULL OR company_id=1")
    con.execute("UPDATE total_balances SET company_id=COALESCE((SELECT company_id FROM parties p WHERE p.id=total_balances.party_id), 1) WHERE company_id IS NULL OR company_id=1")
    con.execute("UPDATE daily_reports SET company_id=COALESCE((SELECT company_id FROM parties p WHERE p.id=daily_reports.party_id), 1) WHERE company_id IS NULL OR company_id=1")
    con.execute("UPDATE history_notes SET company_id=COALESCE((SELECT company_id FROM parties p WHERE p.id=history_notes.party_id), 1) WHERE company_id IS NULL OR company_id=1")
    con.execute("DROP INDEX IF EXISTS idx_parties_company_code")
    con.execute("CREATE UNIQUE INDEX IF NOT EXISTS idx_parties_company_code ON parties(company_id, code)")
    con.execute("CREATE INDEX IF NOT EXISTS idx_parties_company ON parties(company_id)")
    con.execute("CREATE INDEX IF NOT EXISTS idx_entries_company_party_date ON ledger_entries(company_id, party_id, entry_date)")
    con.execute("CREATE INDEX IF NOT EXISTS idx_daily_company ON daily_reports(company_id, report_date)")


def _repair_parties_old_fk_references(con: sqlite3.Connection) -> None:
    """Repair a failed migration that left foreign keys pointing at parties_old."""
    broken = con.execute(
        """
        SELECT COUNT(*) AS c
        FROM sqlite_master
        WHERE type='table' AND sql LIKE '%parties_old%'
        """
    ).fetchone()["c"]
    if not broken:
        return

    con.commit()
    con.execute("PRAGMA foreign_keys=OFF")
    try:
        tables = [
            (
                "ledger_entries",
                """
                CREATE TABLE ledger_entries (
                    id INTEGER PRIMARY KEY,
                    company_id INTEGER DEFAULT 1,
                    party_id INTEGER REFERENCES parties(id) ON DELETE SET NULL,
                    entry_date TEXT,
                    description TEXT,
                    width REAL,
                    length REAL,
                    quantity_in REAL,
                    quantity_out REAL,
                    area REAL,
                    price REAL,
                    amount_in REAL NOT NULL DEFAULT 0,
                    amount_out REAL NOT NULL DEFAULT 0,
                    measure TEXT,
                    serial_no TEXT,
                    note TEXT,
                    source_sheet TEXT,
                    source_row INTEGER,
                    source_hash TEXT UNIQUE,
                    created_at TEXT NOT NULL
                )
                """,
                "id, company_id, party_id, entry_date, description, width, length, quantity_in, quantity_out, area, price, amount_in, amount_out, measure, serial_no, note, source_sheet, source_row, source_hash, created_at",
            ),
            (
                "total_balances",
                """
                CREATE TABLE total_balances (
                    id INTEGER PRIMARY KEY,
                    company_id INTEGER DEFAULT 1,
                    party_id INTEGER NOT NULL REFERENCES parties(id) ON DELETE CASCADE,
                    new_debt REAL NOT NULL DEFAULT 0,
                    old_debt REAL NOT NULL DEFAULT 0,
                    total REAL NOT NULL DEFAULT 0,
                    updated_at TEXT NOT NULL,
                    UNIQUE(party_id)
                )
                """,
                "id, company_id, party_id, new_debt, old_debt, total, updated_at",
            ),
            (
                "daily_reports",
                """
                CREATE TABLE daily_reports (
                    id INTEGER PRIMARY KEY,
                    company_id INTEGER DEFAULT 1,
                    party_id INTEGER NOT NULL REFERENCES parties(id) ON DELETE CASCADE,
                    report_date TEXT,
                    office_debt REAL NOT NULL DEFAULT 0,
                    region_debt REAL NOT NULL DEFAULT 0,
                    payment REAL NOT NULL DEFAULT 0,
                    balance REAL NOT NULL DEFAULT 0,
                    balance_note TEXT,
                    updated_at TEXT NOT NULL,
                    UNIQUE(party_id, report_date)
                )
                """,
                "id, company_id, party_id, report_date, office_debt, region_debt, payment, balance, balance_note, updated_at",
            ),
            (
                "history_notes",
                """
                CREATE TABLE history_notes (
                    id INTEGER PRIMARY KEY,
                    company_id INTEGER DEFAULT 1,
                    party_id INTEGER REFERENCES parties(id) ON DELETE SET NULL,
                    note_date TEXT,
                    note TEXT NOT NULL,
                    source_sheet TEXT,
                    source_cell TEXT,
                    created_at TEXT NOT NULL
                )
                """,
                "id, company_id, party_id, note_date, note, source_sheet, source_cell, created_at",
            ),
        ]
        for table, create_sql, columns in tables:
            row = con.execute("SELECT sql FROM sqlite_master WHERE type='table' AND name=?", (table,)).fetchone()
            if not row or "parties_old" not in (row["sql"] or ""):
                continue
            temp_table = f"{table}__broken_fk"
            con.execute(f"DROP TABLE IF EXISTS {temp_table}")
            con.execute(f"ALTER TABLE {table} RENAME TO {temp_table}")
            con.execute(create_sql)
            available = _column_names(con, temp_table)
            insert_columns = [col.strip() for col in columns.split(",") if col.strip() in available]
            col_sql = ", ".join(insert_columns)
            con.execute(f"INSERT INTO {table}({col_sql}) SELECT {col_sql} FROM {temp_table}")
            con.execute(f"DROP TABLE {temp_table}")
        con.commit()
    finally:
        con.execute("PRAGMA foreign_keys=ON")


def company_id_for_kind(con: sqlite3.Connection, kind: str) -> int:
    row = con.execute("SELECT id FROM companies WHERE kind=? AND active=1 ORDER BY id LIMIT 1", (kind,)).fetchone()
    return int(row["id"]) if row else OFFICE_COMPANY_ID


def list_companies(con: sqlite3.Connection) -> list[sqlite3.Row]:
    return list(con.execute("SELECT id, name, kind, active, created_at FROM companies WHERE active=1 ORDER BY id"))


@contextmanager
def transaction(con: sqlite3.Connection):
    try:
        con.execute("BEGIN")
        yield
        con.commit()
    except Exception:
        con.rollback()
        raise


def init_db(con: sqlite3.Connection) -> None:
    _ensure_default_companies(con)
    _repair_parties_old_fk_references(con)
    con.executescript(
        """
        CREATE TABLE IF NOT EXISTS parties (
            id INTEGER PRIMARY KEY,
            company_id INTEGER NOT NULL DEFAULT 1 REFERENCES companies(id),
            code TEXT,
            name TEXT NOT NULL,
            template_key TEXT NOT NULL,
            kind TEXT NOT NULL,
            opening_balance REAL NOT NULL DEFAULT 0,
            old_debt REAL NOT NULL DEFAULT 0,
            active INTEGER NOT NULL DEFAULT 1,
            note TEXT,
            created_at TEXT NOT NULL
        );

        CREATE TABLE IF NOT EXISTS ledger_entries (
            id INTEGER PRIMARY KEY,
            company_id INTEGER NOT NULL DEFAULT 1 REFERENCES companies(id),
            party_id INTEGER REFERENCES parties(id) ON DELETE SET NULL,
            entry_date TEXT,
            description TEXT,
            width REAL,
            length REAL,
            quantity_in REAL,
            quantity_out REAL,
            area REAL,
            price REAL,
            amount_in REAL NOT NULL DEFAULT 0,
            amount_out REAL NOT NULL DEFAULT 0,
            measure TEXT,
            serial_no TEXT,
            note TEXT,
            source_sheet TEXT,
            source_row INTEGER,
            source_hash TEXT UNIQUE,
            created_at TEXT NOT NULL
        );

        CREATE TABLE IF NOT EXISTS total_balances (
            id INTEGER PRIMARY KEY,
            company_id INTEGER NOT NULL DEFAULT 1 REFERENCES companies(id),
            party_id INTEGER NOT NULL REFERENCES parties(id) ON DELETE CASCADE,
            new_debt REAL NOT NULL DEFAULT 0,
            old_debt REAL NOT NULL DEFAULT 0,
            total REAL NOT NULL DEFAULT 0,
            updated_at TEXT NOT NULL,
            UNIQUE(party_id)
        );

        CREATE TABLE IF NOT EXISTS daily_reports (
            id INTEGER PRIMARY KEY,
            company_id INTEGER NOT NULL DEFAULT 1 REFERENCES companies(id),
            party_id INTEGER NOT NULL REFERENCES parties(id) ON DELETE CASCADE,
            report_date TEXT,
            office_debt REAL NOT NULL DEFAULT 0,
            region_debt REAL NOT NULL DEFAULT 0,
            payment REAL NOT NULL DEFAULT 0,
            balance REAL NOT NULL DEFAULT 0,
            balance_note TEXT,
            updated_at TEXT NOT NULL,
            UNIQUE(party_id, report_date)
        );

        CREATE TABLE IF NOT EXISTS history_notes (
            id INTEGER PRIMARY KEY,
            company_id INTEGER NOT NULL DEFAULT 1 REFERENCES companies(id),
            party_id INTEGER REFERENCES parties(id) ON DELETE SET NULL,
            note_date TEXT,
            note TEXT NOT NULL,
            source_sheet TEXT,
            source_cell TEXT,
            created_at TEXT NOT NULL
        );

        CREATE TABLE IF NOT EXISTS import_batches (
            id INTEGER PRIMARY KEY,
            file_name TEXT NOT NULL,
            imported_at TEXT NOT NULL,
            status TEXT NOT NULL,
            rows_imported INTEGER NOT NULL DEFAULT 0,
            error TEXT
        );

        CREATE TABLE IF NOT EXISTS products (
            id INTEGER PRIMARY KEY,
            company_id INTEGER NOT NULL DEFAULT 1 REFERENCES companies(id),
            name TEXT NOT NULL,
            category TEXT,
            unit TEXT,
            quantity REAL NOT NULL DEFAULT 0,
            last_price REAL NOT NULL DEFAULT 0,
            note TEXT,
            created_at TEXT NOT NULL,
            updated_at TEXT NOT NULL
        );

        CREATE INDEX IF NOT EXISTS idx_entries_party_date ON ledger_entries(party_id, entry_date);
        CREATE INDEX IF NOT EXISTS idx_entries_desc ON ledger_entries(description);
        CREATE INDEX IF NOT EXISTS idx_entries_serial ON ledger_entries(serial_no);
        CREATE INDEX IF NOT EXISTS idx_daily_balance ON daily_reports(balance);
        DELETE FROM history_notes
        WHERE rowid NOT IN (
            SELECT MIN(rowid)
            FROM history_notes
            GROUP BY source_cell, note
        );
        CREATE UNIQUE INDEX IF NOT EXISTS idx_history_unique_source ON history_notes(source_cell, note);
        """
    )
    _migrate_company_columns(con)
    con.execute("UPDATE parties SET template_key='purchase', kind='purchase' WHERE template_key='purchase_serial'")
    con.execute("UPDATE parties SET template_key='sale', kind='sale' WHERE template_key='afiq_sale'")
    con.execute("CREATE INDEX IF NOT EXISTS idx_parties_code ON parties(company_id, code)")
    con.execute("CREATE INDEX IF NOT EXISTS idx_parties_name ON parties(company_id, name)")
    con.execute("CREATE INDEX IF NOT EXISTS idx_products_name ON products(company_id, name)")
    con.execute("CREATE UNIQUE INDEX IF NOT EXISTS idx_products_company_name ON products(company_id, name)")
    con.commit()


def _backup_dir(path: Path = DB_PATH) -> Path:
    backup_dir = path.parent / "backups"
    backup_dir.mkdir(parents=True, exist_ok=True)
    return backup_dir


def _backup_timestamp_from_path(path: Path) -> datetime:
    match = re.search(r"eoffice_[a-zA-Z0-9_-]+_(\d{4}-\d{2}-\d{2}_\d{2}-\d{2}-\d{2})\.db$", path.name)
    if match:
        try:
            return datetime.strptime(match.group(1), "%Y-%m-%d_%H-%M-%S")
        except ValueError:
            pass
    try:
        return datetime.fromtimestamp(path.stat().st_mtime)
    except OSError:
        return datetime.min


def backup_db(path: Path = DB_PATH, label: str = "manual") -> Path | None:
    if not path.exists():
        return None
    backup_dir = _backup_dir(path)
    stamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
    safe_label = re.sub(r"[^a-zA-Z0-9_-]+", "_", label).strip("_") or "manual"
    target = backup_dir / f"eoffice_{safe_label}_{stamp}.db"
    source = sqlite3.connect(path)
    dest = sqlite3.connect(target)
    try:
        source.backup(dest)
    finally:
        dest.close()
        source.close()
    return target


def cleanup_old_backups(path: Path = DB_PATH, retention_days: int = BACKUP_RETENTION_DAYS) -> int:
    cutoff = datetime.now() - timedelta(days=retention_days)
    removed = 0
    for backup in _backup_dir(path).glob("eoffice_auto_*.db"):
        if _backup_timestamp_from_path(backup) >= cutoff:
            continue
        try:
            backup.unlink()
            removed += 1
        except OSError:
            continue
    return removed


def ensure_daily_backup(path: Path = DB_PATH, retention_days: int = BACKUP_RETENTION_DAYS) -> Path | None:
    if not path.exists():
        return None
    backup_dir = _backup_dir(path)
    today = datetime.now().strftime("%Y-%m-%d")
    if any(backup_dir.glob(f"eoffice_auto_{today}_*.db")):
        cleanup_old_backups(path, retention_days)
        return None
    created = backup_db(path, label="auto")
    cleanup_old_backups(path, retention_days)
    return created


def list_backups(path: Path = DB_PATH) -> list[BackupInfo]:
    backups: list[BackupInfo] = []
    for backup in _backup_dir(path).glob("eoffice_*.db"):
        try:
            stat = backup.stat()
        except OSError:
            continue
        backups.append(
            BackupInfo(
                path=backup,
                name=backup.name,
                created_at=datetime.fromtimestamp(stat.st_mtime),
                size_bytes=stat.st_size,
            )
        )
    return sorted(backups, key=lambda item: item.created_at, reverse=True)


def restore_db_from_backup(backup_path: Path, db_path: Path = DB_PATH) -> None:
    if not backup_path.exists():
        raise FileNotFoundError(f"Backup faylı tapılmadı: {backup_path}")
    backup_db(db_path, label="before_restore")
    for suffix in ("", "-wal", "-shm"):
        target = Path(str(db_path) + suffix)
        if target.exists():
            target.unlink()
    shutil.copy2(backup_path, db_path)


def next_code(con: sqlite3.Connection, company_id: int = OFFICE_COMPANY_ID) -> str:
    nums: list[int] = []
    for row in con.execute("SELECT code FROM parties WHERE company_id=? AND code LIKE '#%'", (company_id,)):
        try:
            nums.append(int(str(row["code"])[1:].rstrip("R")))
        except ValueError:
            continue
    return f"#{(max(nums) if nums else 0) + 1}"


def create_party(
    con: sqlite3.Connection,
    name: str,
    template_key: str,
    code: str | None = None,
    opening_balance: float = 0,
    old_debt: float = 0,
    note: str | None = None,
    company_id: int = OFFICE_COMPANY_ID,
) -> int:
    template_key = normalize_template_key(template_key)
    template = TEMPLATES[template_key]
    now = datetime.now().isoformat(timespec="seconds")
    code = code or next_code(con, company_id)
    cur = con.execute(
        """
        INSERT INTO parties(company_id, code, name, template_key, kind, opening_balance, old_debt, note, created_at)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
        ON CONFLICT(company_id, code) DO UPDATE SET
            name=excluded.name,
            template_key=excluded.template_key,
            kind=excluded.kind,
            old_debt=MAX(parties.old_debt, excluded.old_debt),
            note=COALESCE(parties.note, excluded.note)
        RETURNING id
        """,
        (company_id, code, name, template_key, template.kind, opening_balance, old_debt, note, now),
    )
    return int(cur.fetchone()["id"])


def find_or_create_party(
    con: sqlite3.Connection,
    name: str,
    template_key: str,
    code: str | None = None,
    old_debt: float = 0,
    note: str | None = None,
    company_id: int = OFFICE_COMPANY_ID,
) -> int:
    template_key = normalize_template_key(template_key)
    name = (name or "Adsız").strip()
    if code:
        row = con.execute("SELECT id FROM parties WHERE company_id=? AND code=?", (company_id, code)).fetchone()
        if row:
            return int(row["id"])
    row = con.execute("SELECT id FROM parties WHERE company_id=? AND lower(name)=lower(?)", (company_id, name)).fetchone()
    if row:
        return int(row["id"])
    return create_party(con, name, template_key, code=code, old_debt=old_debt, note=note, company_id=company_id)


def add_ledger_entry(con: sqlite3.Connection, **values) -> bool:
    now = datetime.now().isoformat(timespec="seconds")
    values.setdefault("created_at", now)
    if values.get("company_id") is None and values.get("party_id") is not None:
        row = con.execute("SELECT company_id FROM parties WHERE id=?", (values.get("party_id"),)).fetchone()
        values["company_id"] = int(row["company_id"]) if row else OFFICE_COMPANY_ID
    values.setdefault("company_id", OFFICE_COMPANY_ID)
    values.setdefault("amount_in", 0)
    values.setdefault("amount_out", 0)
    cols = [
        "company_id",
        "party_id",
        "entry_date",
        "description",
        "width",
        "length",
        "quantity_in",
        "quantity_out",
        "area",
        "price",
        "amount_in",
        "amount_out",
        "measure",
        "serial_no",
        "note",
        "source_sheet",
        "source_row",
        "source_hash",
        "created_at",
    ]
    data = [(0 if col in {"amount_in", "amount_out"} and values.get(col) is None else values.get(col)) for col in cols]
    placeholders = ",".join("?" for _ in cols)
    try:
        con.execute(f"INSERT INTO ledger_entries({','.join(cols)}) VALUES ({placeholders})", data)
        return True
    except sqlite3.IntegrityError:
        return False


def create_empty_ledger_entry(con: sqlite3.Connection, party_id: int) -> int:
    now = datetime.now().isoformat(timespec="microseconds")
    today = datetime.now().date().isoformat()
    source_hash = f"manual:{party_id}:{now}"
    party = con.execute("SELECT company_id FROM parties WHERE id=?", (party_id,)).fetchone()
    company_id = int(party["company_id"]) if party else OFFICE_COMPANY_ID
    con.execute(
        """
        INSERT INTO ledger_entries(company_id, party_id, entry_date, description, amount_in, amount_out, source_sheet, source_row, source_hash, created_at)
        VALUES (?, ?, ?, '', 0, 0, 'manual', 0, ?, ?)
        """,
        (company_id, party_id, today, source_hash, now),
    )
    entry_id = int(con.execute("SELECT last_insert_rowid() AS id").fetchone()["id"])
    con.commit()
    return entry_id


def update_party_cell(con: sqlite3.Connection, party_id: int, field: str, value: str) -> None:
    allowed = {"code", "name", "template_key", "old_debt", "note"}
    if field not in allowed:
        raise ValueError(f"{field} sahəsi dəyişdirilə bilməz")
    stored_value: object = value.strip() or None
    if field == "old_debt":
        stored_value = _parse_user_number(value or "0", "Köhnə borc rəqəm olmalıdır")
    if field == "template_key":
        reverse = {template.name.lower(): key for key, template in TEMPLATES.items()}
        stored_value = reverse.get(str(stored_value).lower(), stored_value)
        stored_value = normalize_template_key(str(stored_value))
        if stored_value not in TEMPLATES:
            raise ValueError("Şablon adı düzgün deyil")
        con.execute(
            "UPDATE parties SET template_key=?, kind=? WHERE id=?",
            (stored_value, TEMPLATES[str(stored_value)].kind, party_id),
        )
    else:
        con.execute(f"UPDATE parties SET {field}=? WHERE id=?", (stored_value, party_id))
    party = con.execute("SELECT company_id FROM parties WHERE id=?", (party_id,)).fetchone()
    recompute_balances(con, int(party["company_id"] or OFFICE_COMPANY_ID) if party else None)


def upsert_product(
    con: sqlite3.Connection,
    name: str,
    quantity: float = 0,
    last_price: float = 0,
    unit: str | None = None,
    category: str | None = None,
    note: str | None = None,
    company_id: int = OFFICE_COMPANY_ID,
) -> int | None:
    name = (name or "").strip()
    if not name:
        return None
    now = datetime.now().isoformat(timespec="seconds")
    cur = con.execute(
        """
        INSERT INTO products(company_id, name, category, unit, quantity, last_price, note, created_at, updated_at)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
        ON CONFLICT(company_id, name) DO UPDATE SET
            quantity=products.quantity + excluded.quantity,
            last_price=CASE WHEN excluded.last_price != 0 THEN excluded.last_price ELSE products.last_price END,
            unit=COALESCE(excluded.unit, products.unit),
            category=COALESCE(excluded.category, products.category),
            note=COALESCE(excluded.note, products.note),
            updated_at=excluded.updated_at
        RETURNING id
        """,
        (company_id, name, category, unit, quantity, last_price, note, now, now),
    )
    product_id = cur.fetchone()["id"]
    con.commit()
    return int(product_id)


def search_products(con: sqlite3.Connection, query: str = "", limit: int = 300, company_id: int | None = None) -> list[sqlite3.Row]:
    q = f"%{query.strip()}%"
    company_filter = "" if company_id is None else "AND p.company_id=?"
    ledger_company_filter = "" if company_id is None else "AND e.company_id=p.company_id"
    params: tuple[object, ...] = (query.strip(), q, q, limit) if company_id is None else (query.strip(), q, q, company_id, limit)
    return list(
        con.execute(
            f"""
            SELECT p.id, p.name, p.category, p.unit, p.quantity, p.last_price, p.note, p.updated_at,
                   (
                       SELECT COUNT(*)
                       FROM ledger_entries e
                       WHERE lower(trim(e.description))=lower(trim(p.name))
                         {ledger_company_filter}
                   ) AS usage_count,
                   (
                       SELECT MAX(COALESCE(e.entry_date, substr(e.created_at, 1, 10)))
                       FROM ledger_entries e
                       WHERE lower(trim(e.description))=lower(trim(p.name))
                         {ledger_company_filter}
                   ) AS last_used
            FROM products p
            WHERE (?='' OR p.name LIKE ? OR p.category LIKE ?)
              {company_filter}
            ORDER BY id ASC, name
            LIMIT ?
            """,
            params,
        )
    )


def product_usage_rows(con: sqlite3.Connection, product_name: str, limit: int = 300, company_id: int | None = None) -> list[sqlite3.Row]:
    name = product_name.strip()
    if not name:
        return []
    company_filter = "" if company_id is None else "AND e.company_id=?"
    params: tuple[object, ...] = (name, limit) if company_id is None else (name, company_id, limit)
    return list(
        con.execute(
            f"""
            SELECT e.entry_date, p.code, p.name AS party_name, e.quantity_in, e.quantity_out,
                   e.price, e.amount_in, e.amount_out, e.measure, e.note
            FROM ledger_entries e
            LEFT JOIN parties p ON p.id=e.party_id AND p.company_id=e.company_id
            WHERE lower(trim(e.description))=lower(trim(?))
              {company_filter}
            ORDER BY COALESCE(e.entry_date, e.created_at) DESC, e.id DESC
            LIMIT ?
            """,
            params,
        )
    )


def update_product_cell(con: sqlite3.Connection, product_id: int, field: str, value: str) -> None:
    allowed = {"name", "category", "unit", "quantity", "last_price", "note"}
    if field not in allowed:
        raise ValueError(f"{field} dəyişdirilə bilməz")
    stored_value: object = value.strip() or None
    if field in {"quantity", "last_price"}:
        stored_value = _parse_user_number(value or "0", "Say və qiymət rəqəm olmalıdır")
    con.execute(
        f"UPDATE products SET {field}=?, updated_at=? WHERE id=?",
        (stored_value, datetime.now().isoformat(timespec="seconds"), product_id),
    )


def delete_ledger_entries(con: sqlite3.Connection, entry_ids: list[int]) -> None:
    if not entry_ids:
        return
    company_ids = [int(row["company_id"] or OFFICE_COMPANY_ID) for row in con.execute(
        f"SELECT DISTINCT company_id FROM ledger_entries WHERE id IN ({','.join('?' for _ in entry_ids)})",
        entry_ids,
    )]
    con.executemany("DELETE FROM ledger_entries WHERE id=?", [(entry_id,) for entry_id in entry_ids])
    for company_id in company_ids:
        recompute_balances(con, company_id)


def add_audit_log(con: sqlite3.Connection, party_id: int, message: str) -> None:
    now = datetime.now()
    source_cell = f"audit:{now.strftime('%Y%m%d%H%M%S%f')}"
    party = con.execute("SELECT company_id FROM parties WHERE id=?", (party_id,)).fetchone()
    company_id = int(party["company_id"] or OFFICE_COMPANY_ID) if party else OFFICE_COMPANY_ID
    con.execute(
        """
        INSERT OR IGNORE INTO history_notes(company_id, party_id, note_date, note, source_sheet, source_cell, created_at)
        VALUES (?, ?, ?, ?, 'audit', ?, ?)
        """,
        (company_id, party_id, now.date().isoformat(), message, source_cell, now.isoformat(timespec="seconds")),
    )
    con.commit()


def delete_parties(con: sqlite3.Connection, party_ids: list[int]) -> None:
    if not party_ids:
        return
    with transaction(con):
        for pid in party_ids:
            con.execute("DELETE FROM ledger_entries WHERE party_id=?", (pid,))
            con.execute("DELETE FROM total_balances WHERE party_id=?", (pid,))
            con.execute("DELETE FROM daily_reports WHERE party_id=?", (pid,))
            con.execute("DELETE FROM history_notes WHERE party_id=?", (pid,))
            con.execute("DELETE FROM parties WHERE id=?", (pid,))


def delete_products(con: sqlite3.Connection, product_ids: list[int]) -> None:
    if not product_ids:
        return
    con.executemany("DELETE FROM products WHERE id=?", [(pid,) for pid in product_ids])
    con.commit()


def clear_all_data(con: sqlite3.Connection, company_id: int | None = None) -> None:
    if company_id is None:
        con.executescript(
            """
            DELETE FROM ledger_entries;
            DELETE FROM total_balances;
            DELETE FROM daily_reports;
            DELETE FROM history_notes;
            DELETE FROM import_batches;
            DELETE FROM products;
            DELETE FROM parties;
            """
        )
    else:
        con.execute("DELETE FROM ledger_entries WHERE company_id=?", (company_id,))
        con.execute("DELETE FROM total_balances WHERE company_id=?", (company_id,))
        con.execute("DELETE FROM daily_reports WHERE company_id=?", (company_id,))
        con.execute("DELETE FROM history_notes WHERE company_id=?", (company_id,))
        con.execute("DELETE FROM products WHERE company_id=?", (company_id,))
        con.execute("DELETE FROM parties WHERE company_id=?", (company_id,))
    con.commit()


def recompute_balances(con: sqlite3.Connection, company_id: int | None = None) -> None:
    now = datetime.now().isoformat(timespec="seconds")
    today = datetime.now().date().isoformat()
    params: tuple[object, ...] = () if company_id is None else (company_id,)
    company_filter = "" if company_id is None else "WHERE p.company_id=?"
    rows = con.execute(
        f"""
        SELECT p.id, p.company_id, p.old_debt,
               COALESCE(SUM(e.amount_out), 0) - COALESCE(SUM(e.amount_in), 0) AS new_debt
        FROM parties p
        LEFT JOIN ledger_entries e ON e.party_id=p.id AND e.company_id=p.company_id
        {company_filter}
        GROUP BY p.id
        """,
        params,
    ).fetchall()
    for row in rows:
        new_debt = float(row["new_debt"] or 0)
        old_debt = float(row["old_debt"] or 0)
        total = new_debt + old_debt
        cid = int(row["company_id"] or OFFICE_COMPANY_ID)
        con.execute(
            """
            INSERT INTO total_balances(company_id, party_id, new_debt, old_debt, total, updated_at)
            VALUES (?, ?, ?, ?, ?, ?)
            ON CONFLICT(party_id) DO UPDATE SET
                company_id=excluded.company_id,
                new_debt=excluded.new_debt,
                old_debt=excluded.old_debt,
                total=excluded.total,
                updated_at=excluded.updated_at
            """,
            (cid, row["id"], new_debt, old_debt, total, now),
        )
        con.execute(
            """
            INSERT INTO daily_reports(company_id, party_id, report_date, office_debt, region_debt, payment, balance, updated_at)
            VALUES (?, ?, ?, ?, 0, 0, ?, ?)
            ON CONFLICT(party_id, report_date) DO UPDATE SET
                company_id=excluded.company_id,
                office_debt=excluded.office_debt,
                balance=excluded.office_debt + daily_reports.region_debt - daily_reports.payment,
                updated_at=excluded.updated_at
            """,
            (cid, row["id"], today, new_debt, new_debt, now),
        )


def recompute_all_ledger_entries(con: sqlite3.Connection) -> None:
    entry_ids = [row["id"] for row in con.execute("SELECT id FROM ledger_entries ORDER BY id ASC").fetchall()]
    for entry_id in entry_ids:
        _recompute_ledger_entry(con, int(entry_id))
    recompute_balances(con)


def dashboard_stats(con: sqlite3.Connection, company_id: int | None = None) -> dict[str, float]:
    cid_filter = "" if company_id is None else "WHERE p.company_id=?"
    params: tuple[object, ...] = () if company_id is None else (company_id,)
    row = con.execute(
        f"""
        WITH party_flow AS (
            SELECT
                p.id AS party_id,
                COALESCE(SUM(le.amount_in), 0) AS total_in,
                COALESCE(SUM(le.amount_out), 0) AS total_out
            FROM parties p
            LEFT JOIN ledger_entries le ON le.party_id = p.id AND le.company_id=p.company_id
            {cid_filter}
            GROUP BY p.id
        )
        SELECT
            (SELECT COUNT(*) FROM parties p {cid_filter}) AS party_count,
            COALESCE(SUM(CASE WHEN (pf.total_out - pf.total_in) > 0 THEN (pf.total_out - pf.total_in) ELSE 0 END), 0) AS receivable,
            COALESCE(SUM(CASE WHEN (pf.total_in - pf.total_out) > 0 THEN (pf.total_in - pf.total_out) ELSE 0 END), 0) AS payable,
            COALESCE(SUM(pf.total_in), 0) AS total_in,
            COALESCE(SUM(pf.total_out), 0) AS total_out
        FROM party_flow pf
        """,
        params + params,
    ).fetchone()
    if company_id is None:
        entries = con.execute("SELECT COUNT(*) AS c FROM ledger_entries").fetchone()["c"]
    else:
        entries = con.execute("SELECT COUNT(*) AS c FROM ledger_entries WHERE company_id=?", (company_id,)).fetchone()["c"]
    return {
        "party_count": float(row["party_count"] or 0),
        "receivable": float(row["receivable"] or 0),
        "payable": float(row["payable"] or 0),
        "total_in": float(row["total_in"] or 0),
        "total_out": float(row["total_out"] or 0),
        "entries": float(entries or 0),
    }


def period_start(period: str) -> str:
    today = date.today()
    if period == "daily":
        start = today
    elif period == "weekly":
        start = today - timedelta(days=today.weekday())
    elif period == "monthly":
        start = today.replace(day=1)
    elif period == "yearly":
        start = today.replace(month=1, day=1)
    else:
        start = date(1900, 1, 1)
    return start.isoformat()


def period_stats(con: sqlite3.Connection, period: str = "monthly", company_id: int | None = None) -> dict[str, float]:
    start = period_start(period)
    company_filter = "" if company_id is None else "AND company_id=?"
    params: tuple[object, ...] = (start,) if company_id is None else (start, company_id)
    row = con.execute(
        f"""
        SELECT COUNT(*) AS entries,
               COALESCE(SUM(amount_in), 0) AS amount_in,
               COALESCE(SUM(amount_out), 0) AS amount_out,
               COALESCE(SUM(amount_out - amount_in), 0) AS net
        FROM ledger_entries
        WHERE COALESCE(entry_date, created_at) >= ?
          {company_filter}
        """,
        params,
    ).fetchone()
    return {
        "entries": float(row["entries"] or 0),
        "amount_in": float(row["amount_in"] or 0),
        "amount_out": float(row["amount_out"] or 0),
        "net": float(row["net"] or 0),
    }


def chart_series(con: sqlite3.Connection, period: str = "monthly", company_id: int | None = None) -> list[sqlite3.Row]:
    start = period_start(period)
    if period == "yearly":
        bucket = "substr(COALESCE(entry_date, created_at), 1, 7)"
    else:
        bucket = "substr(COALESCE(entry_date, created_at), 1, 10)"
    company_filter = "" if company_id is None else "AND company_id=?"
    params: tuple[object, ...] = (start,) if company_id is None else (start, company_id)
    return list(
        con.execute(
            f"""
            SELECT {bucket} AS bucket,
                   COALESCE(SUM(amount_in), 0) AS amount_in,
                   COALESCE(SUM(amount_out), 0) AS amount_out,
                   COALESCE(SUM(amount_out - amount_in), 0) AS net
            FROM ledger_entries
            WHERE COALESCE(entry_date, created_at) >= ?
              {company_filter}
            GROUP BY bucket
            ORDER BY bucket
            LIMIT 90
            """,
            params,
        )
    )


def top_debtors(con: sqlite3.Connection, limit: int = 10, company_id: int | None = None) -> list[sqlite3.Row]:
    cid_filter = "" if company_id is None else "WHERE p.company_id=?"
    params: tuple[object, ...] = (limit,) if company_id is None else (company_id, limit)
    return list(
        con.execute(
            f"""
            SELECT p.code, p.name, p.template_key, tb.total
            FROM total_balances tb
            JOIN parties p ON p.id=tb.party_id AND p.company_id=tb.company_id
            {cid_filter}
            ORDER BY tb.total DESC
            LIMIT ?
            """,
            params,
        )
    )


def template_breakdown(con: sqlite3.Connection, company_id: int | None = None) -> list[sqlite3.Row]:
    cid_filter = "" if company_id is None else "WHERE p.company_id=?"
    params: tuple[object, ...] = () if company_id is None else (company_id,)
    return list(
        con.execute(
            f"""
            SELECT p.template_key, COUNT(*) AS party_count,
                   COALESCE(SUM(tb.total), 0) AS total
            FROM parties p
            LEFT JOIN total_balances tb ON tb.party_id=p.id AND tb.company_id=p.company_id
            {cid_filter}
            GROUP BY p.template_key
            ORDER BY party_count DESC
            """,
            params,
        )
    )


def search_parties(con: sqlite3.Connection, query: str = "", limit: int = 200, offset: int = 0, company_id: int | None = None) -> Iterable[sqlite3.Row]:
    q = f"%{query.strip()}%"
    cid_filter = "" if company_id is None else "AND p.company_id=?"
    params: tuple[object, ...] = (query.strip(), q, q) if company_id is None else (query.strip(), q, q, company_id)
    return con.execute(
        f"""
        SELECT p.id, p.code, p.name, p.template_key, p.kind,
               COALESCE(tb.new_debt, 0) AS new_debt,
               COALESCE(tb.old_debt, p.old_debt, 0) AS old_debt,
               COALESCE(tb.total, p.old_debt, 0) AS total,
               (SELECT MAX(entry_date) FROM ledger_entries e WHERE e.party_id=p.id AND e.company_id=p.company_id) AS last_entry_date
        FROM parties p
        LEFT JOIN total_balances tb ON tb.party_id=p.id AND tb.company_id=p.company_id
        WHERE (?='' OR p.name LIKE ? OR p.code LIKE ?) {cid_filter}
        ORDER BY ABS(COALESCE(tb.total, 0)) DESC, p.name
        LIMIT ? OFFSET ?
        """,
        params + (limit, offset),
    )


def ledger_for_party(con: sqlite3.Connection, party_id: int, limit: int = 500) -> Iterable[sqlite3.Row]:
    return con.execute(
        """
        SELECT id, entry_date, description, width, length, quantity_in, quantity_out, area, price,
               amount_in, amount_out, measure, serial_no, note, source_sheet, source_row
        FROM ledger_entries
        WHERE party_id=?
          AND company_id=(SELECT company_id FROM parties WHERE id=?)
        ORDER BY entry_date ASC, id ASC
        LIMIT ?
        """,
        (party_id, party_id, limit),
    )


def debt_increase_rows(con: sqlite3.Connection, party_id: int, limit: int = 300) -> list[sqlite3.Row]:
    return list(
        con.execute(
            """
            SELECT COALESCE(entry_date, substr(created_at, 1, 10)) AS debt_date,
                   COALESCE(SUM(amount_in), 0) AS amount_in,
                   COALESCE(SUM(amount_out), 0) AS amount_out,
                   COALESCE(SUM(amount_out - amount_in), 0) AS increase,
                   COUNT(*) AS entry_count,
                   GROUP_CONCAT(NULLIF(description, ''), ', ') AS products
            FROM ledger_entries
            WHERE party_id=?
              AND company_id=(SELECT company_id FROM parties WHERE id=?)
            GROUP BY debt_date
            HAVING (amount_in + amount_out) > 0.001
            ORDER BY debt_date DESC
            LIMIT ?
            """,
            (party_id, party_id, limit),
        )
    )


def debt_entries_for_party_date(con: sqlite3.Connection, party_id: int, debt_date: str) -> list[sqlite3.Row]:
    return list(
        con.execute(
            """
            SELECT id, entry_date, description, quantity_in, quantity_out, price,
                   amount_in, amount_out, measure, serial_no, note
            FROM ledger_entries
            WHERE party_id=?
              AND company_id=(SELECT company_id FROM parties WHERE id=?)
              AND COALESCE(entry_date, substr(created_at, 1, 10))=?
              AND ABS(COALESCE(amount_in, 0) + COALESCE(amount_out, 0)) > 0.001
            ORDER BY id ASC
            """,
            (party_id, party_id, debt_date),
        )
    )


def party_detail(con: sqlite3.Connection, party_id: int, company_id: int | None = None) -> sqlite3.Row | None:
    company_filter = "" if company_id is None else "AND p.company_id=?"
    params: tuple[object, ...] = (party_id,) if company_id is None else (party_id, company_id)
    return con.execute(
        f"""
        SELECT p.id, p.code, p.name, p.template_key, p.kind, p.note,
               COALESCE(tb.new_debt, 0) AS new_debt,
               COALESCE(tb.old_debt, p.old_debt, 0) AS old_debt,
               COALESCE(tb.total, p.old_debt, 0) AS total,
               COALESCE(SUM(e.amount_in), 0) AS amount_in,
               COALESCE(SUM(e.amount_out), 0) AS amount_out,
               COUNT(e.id) AS entry_count,
               MAX(e.entry_date) AS last_entry_date
        FROM parties p
        LEFT JOIN total_balances tb ON tb.party_id=p.id AND tb.company_id=p.company_id
        LEFT JOIN ledger_entries e ON e.party_id=p.id AND e.company_id=p.company_id
        WHERE p.id=?
          {company_filter}
        GROUP BY p.id
        """,
        params,
    ).fetchone()


def party_notes(con: sqlite3.Connection, party_id: int, limit: int = 500) -> list[sqlite3.Row]:
    return list(
        con.execute(
            """
            SELECT note_date, note, source_sheet, source_cell, created_at
            FROM history_notes
            WHERE party_id=?
              AND company_id=(SELECT company_id FROM parties WHERE id=?)
            ORDER BY COALESCE(note_date, created_at) DESC, id DESC
            LIMIT ?
            """,
            (party_id, party_id, limit),
        )
    )


def daily_reports_for_party(con: sqlite3.Connection, party_id: int, limit: int = 365) -> list[sqlite3.Row]:
    return list(
        con.execute(
            """
            SELECT report_date, office_debt, region_debt, payment, balance, balance_note, updated_at
            FROM daily_reports
            WHERE party_id=?
              AND company_id=(SELECT company_id FROM parties WHERE id=?)
            ORDER BY report_date DESC
            LIMIT ?
            """,
            (party_id, party_id, limit),
        )
    )


def update_daily_report_cell(con: sqlite3.Connection, party_id: int, report_date: str, field: str, value: str) -> None:
    allowed = {"region_debt", "payment", "balance_note"}
    if field not in allowed:
        raise ValueError(f"{field} dəyişdirilə bilməz")
    report_date = _normalize_date(report_date)
    stored_value: object = value.strip() or None
    if field in {"region_debt", "payment"}:
        stored_value = _parse_user_number(value or "0", "Günlük hesabat rəqəm sahəsinə yalnız rəqəm yazın")
    now = datetime.now().isoformat(timespec="seconds")
    party = con.execute("SELECT company_id FROM parties WHERE id=?", (party_id,)).fetchone()
    company_id = int(party["company_id"] or OFFICE_COMPANY_ID) if party else OFFICE_COMPANY_ID
    row = con.execute(
        "SELECT id, office_debt, region_debt, payment FROM daily_reports WHERE company_id=? AND party_id=? AND report_date=?",
        (company_id, party_id, report_date),
    ).fetchone()
    if not row:
        con.execute(
            """
            INSERT INTO daily_reports(company_id, party_id, report_date, office_debt, region_debt, payment, balance, balance_note, updated_at)
            VALUES (?, ?, ?, 0, 0, 0, 0, NULL, ?)
            """,
            (company_id, party_id, report_date, now),
        )
    con.execute(f"UPDATE daily_reports SET {field}=?, updated_at=? WHERE company_id=? AND party_id=? AND report_date=?", (stored_value, now, company_id, party_id, report_date))
    current = con.execute(
        "SELECT office_debt, region_debt, payment FROM daily_reports WHERE company_id=? AND party_id=? AND report_date=?",
        (company_id, party_id, report_date),
    ).fetchone()
    balance = float(current["office_debt"] or 0) + float(current["region_debt"] or 0) - float(current["payment"] or 0)
    con.execute(
        "UPDATE daily_reports SET balance=?, updated_at=? WHERE company_id=? AND party_id=? AND report_date=?",
        (balance, now, company_id, party_id, report_date),
    )


def report_rows(con: sqlite3.Connection, period: str = "daily", limit: int = 300, company_id: int | None = None) -> list[sqlite3.Row]:
    start = period_start(period)
    company_filter = "" if company_id is None else "WHERE p.company_id=?"
    params: tuple[object, ...] = (start, limit) if company_id is None else (start, company_id, limit)
    return list(
        con.execute(
            f"""
            SELECT p.code, p.name, p.template_key,
                   COALESCE(SUM(e.amount_in), 0) AS amount_in,
                   COALESCE(SUM(e.amount_out), 0) AS amount_out,
                   COALESCE(SUM(e.amount_out - e.amount_in), 0) AS net,
                   COALESCE(tb.total, 0) AS total
            FROM parties p
            LEFT JOIN ledger_entries e ON e.party_id=p.id AND e.company_id=p.company_id AND COALESCE(e.entry_date, e.created_at) >= ?
            LEFT JOIN total_balances tb ON tb.party_id=p.id AND tb.company_id=p.company_id
            {company_filter}
            GROUP BY p.id
            HAVING ABS(amount_in) > 0.001 OR ABS(amount_out) > 0.001
            ORDER BY ABS(net) DESC, ABS(total) DESC
            LIMIT ?
            """,
            params,
        )
    )


def combined_daily_report_rows(con: sqlite3.Connection, limit: int = 500) -> list[sqlite3.Row]:
    """Excel hesabat məntiqi: Ofis/Borcu + Rayon/Borcu - Ödəniş = Qalıq."""
    return list(
        con.execute(
            """
            WITH office AS (
                SELECT p.code, p.name, COALESCE(tb.total, p.old_debt, 0) AS office_debt
                FROM parties p
                LEFT JOIN total_balances tb ON tb.party_id=p.id AND tb.company_id=p.company_id
                WHERE p.company_id=?
            ),
            region AS (
                SELECT p.code, p.name, COALESCE(tb.total, p.old_debt, 0) AS region_debt
                FROM parties p
                LEFT JOIN total_balances tb ON tb.party_id=p.id AND tb.company_id=p.company_id
                WHERE p.company_id=?
            ),
            keys AS (
                SELECT code FROM office WHERE code IS NOT NULL
                UNION
                SELECT code FROM region WHERE code IS NOT NULL
            ),
            payments AS (
                SELECT p.code, COALESCE(SUM(dr.payment), 0) AS payment,
                       MAX(NULLIF(dr.balance_note, '')) AS balance_note,
                       MAX(dr.report_date) AS report_date
                FROM daily_reports dr
                JOIN parties p ON p.id=dr.party_id AND p.company_id=dr.company_id
                GROUP BY p.code
            )
            SELECT k.code,
                   COALESCE(o.name, r.name, '') AS name,
                   COALESCE(o.office_debt, 0) AS office_debt,
                   COALESCE(r.region_debt, 0) AS region_debt,
                   COALESCE(pay.payment, 0) AS payment,
                   COALESCE(o.office_debt, 0) + COALESCE(r.region_debt, 0) - COALESCE(pay.payment, 0) AS balance,
                   COALESCE(pay.balance_note, '') AS balance_note,
                   COALESCE(pay.report_date, date('now')) AS report_date
            FROM keys k
            LEFT JOIN office o ON o.code=k.code
            LEFT JOIN region r ON r.code=k.code
            LEFT JOIN payments pay ON pay.code=k.code
            WHERE ABS(COALESCE(o.office_debt, 0)) > 0.001
               OR ABS(COALESCE(r.region_debt, 0)) > 0.001
               OR ABS(COALESCE(pay.payment, 0)) > 0.001
            ORDER BY ABS(balance) DESC, name
            LIMIT ?
            """,
            (OFFICE_COMPANY_ID, REGION_COMPANY_ID, limit),
        )
    )


def overall_report_rows(con: sqlite3.Connection, limit: int = 500, company_id: int | None = None) -> list[sqlite3.Row]:
    company_filter = "" if company_id is None else "AND p.company_id=?"
    params: tuple[object, ...] = (limit,) if company_id is None else (company_id, limit)
    return list(
        con.execute(
            f"""
            SELECT p.code, p.name, p.template_key,
                   COALESCE(mv.total_in, 0) AS total_in,
                   COALESCE(mv.total_out, 0) AS total_out,
                   COALESCE(tb.total, p.old_debt, 0) AS office_debt,
                   COALESCE(dr.region_debt, 0) AS region_debt,
                   COALESCE(dr.payment, 0) AS payment,
                   COALESCE(tb.total, p.old_debt, 0) + COALESCE(dr.region_debt, 0) - COALESCE(dr.payment, 0) AS balance,
                   mv.last_payment_date,
                   mv.last_debt_date,
                   CASE
                       WHEN mv.last_debt_date IS NULL THEN ''
                       WHEN julianday('now') - julianday(mv.last_debt_date) <= 7 THEN 'Yeni borc'
                       WHEN julianday('now') - julianday(mv.last_debt_date) >= 90 THEN 'Köhnə borc'
                       ELSE ''
                   END AS debt_tag,
                   COALESCE(tb.old_debt, p.old_debt, 0) AS old_debt,
                   COALESCE(tb.total, p.old_debt, 0) AS total
            FROM parties p
            LEFT JOIN total_balances tb ON tb.party_id=p.id AND tb.company_id=p.company_id
            LEFT JOIN (
                SELECT
                    company_id,
                    party_id,
                    SUM(COALESCE(amount_in, 0)) AS total_in,
                    SUM(COALESCE(amount_out, 0)) AS total_out,
                    MAX(CASE WHEN COALESCE(amount_in, 0) > 0 THEN COALESCE(entry_date, created_at) END) AS last_payment_date,
                    MAX(CASE WHEN COALESCE(amount_out, 0) > 0 THEN COALESCE(entry_date, created_at) END) AS last_debt_date
                FROM ledger_entries
                GROUP BY company_id, party_id
            ) mv ON mv.party_id=p.id AND mv.company_id=p.company_id
            LEFT JOIN daily_reports dr ON dr.party_id=p.id AND dr.company_id=p.company_id
                AND dr.report_date=(
                    SELECT MAX(d2.report_date)
                    FROM daily_reports d2
                    WHERE d2.party_id=p.id AND d2.company_id=p.company_id
                )
            WHERE (
                  ABS(COALESCE(tb.total, p.old_debt, 0)) > 0.001
               OR ABS(COALESCE(tb.new_debt, 0)) > 0.001
               OR ABS(COALESCE(dr.region_debt, 0)) > 0.001
               OR ABS(COALESCE(dr.payment, 0)) > 0.001
            )
               {company_filter}
            ORDER BY ABS(COALESCE(tb.total, p.old_debt, 0)) DESC, p.name
            LIMIT ?
            """,
            params,
        )
    )


EDITABLE_LEDGER_FIELDS = {
    "entry_date",
    "description",
    "width",
    "length",
    "quantity_in",
    "quantity_out",
    "area",
    "price",
    "amount_in",
    "amount_out",
    "measure",
    "serial_no",
    "note",
}


def update_ledger_cell(con: sqlite3.Connection, entry_id: int, field: str, value: str) -> None:
    if field not in EDITABLE_LEDGER_FIELDS:
        raise ValueError(f"{field} sahəsi əl ilə dəyişdirilə bilməz")
    numeric = {"width", "length", "quantity_in", "quantity_out", "area", "price", "amount_in", "amount_out"}
    stored_value = None if value == "" else value
    if field == "entry_date" and stored_value is None:
        stored_value = datetime.now().date().isoformat()
    elif field == "entry_date" and stored_value is not None:
        stored_value = _normalize_date(str(stored_value))
    if field in {"amount_in", "amount_out"} and stored_value is None:
        stored_value = 0.0
    if field in numeric and stored_value is not None:
        stored_value = _parse_user_number(str(stored_value), "Rəqəm sahəsinə yalnız rəqəm yazın")
    con.execute(f"UPDATE ledger_entries SET {field}=? WHERE id=?", (stored_value, entry_id))
    if field == "description" and stored_value:
        row_for_product = con.execute(
            "SELECT company_id, quantity_in, quantity_out, price, measure FROM ledger_entries WHERE id=?",
            (entry_id,),
        ).fetchone()
        upsert_product(
            con,
            str(stored_value),
            quantity=float(row_for_product["quantity_in"] or row_for_product["quantity_out"] or 0) if row_for_product else 0,
            last_price=float(row_for_product["price"] or 0) if row_for_product else 0,
            unit=row_for_product["measure"] if row_for_product else None,
            company_id=int(row_for_product["company_id"] or OFFICE_COMPANY_ID) if row_for_product else OFFICE_COMPANY_ID,
        )
    if field in {"description", "width", "length", "quantity_in", "quantity_out", "area", "price", "measure"}:
        _recompute_ledger_entry(con, entry_id)
    recompute_balances(con)
