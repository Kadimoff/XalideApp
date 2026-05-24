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


def _normalize_date(value: str) -> str:
    text = value.strip()
    if not text:
        return datetime.now().date().isoformat()
    for fmt in ("%d.%m.%Y", "%d.%m.%y", "%Y-%m-%d"):
        try:
            return datetime.strptime(text, fmt).date().isoformat()
        except ValueError:
            continue
    return text


def _num_text(value: object) -> float | None:
    if value in (None, ""):
        return None
    try:
        return float(str(value).strip().replace(" ", "").replace(",", "."))
    except ValueError:
        return None


def _parse_measure(value: object) -> tuple[float, float] | None:
    if value in (None, ""):
        return None
    parts = re.split(r"[xX*×]", str(value).strip())
    numbers = [_num_text(part) for part in parts]
    numbers = [number for number in numbers if number is not None]
    if len(numbers) < 2:
        return None
    return numbers[0], numbers[1]


def _default_width_for_description(con: sqlite3.Connection, description: str | None, entry_id: int) -> float | None:
    if not description:
        return None
    row = con.execute(
        """
        SELECT width
        FROM ledger_entries
        WHERE id != ?
          AND lower(description)=lower(?)
          AND width IS NOT NULL
          AND width > 0
        ORDER BY entry_date DESC, id DESC
        LIMIT 1
        """,
        (entry_id, description),
    ).fetchone()
    return float(row["width"]) if row else None


def _recompute_ledger_entry(con: sqlite3.Connection, entry_id: int) -> None:
    row = con.execute(
        """
        SELECT id, description, width, length, quantity_in, quantity_out, area, price, measure
        FROM ledger_entries
        WHERE id=?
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
    measure = _parse_measure(row["measure"])

    if width <= 0:
        width = _default_width_for_description(con, row["description"], entry_id) or 0
    if measure:
        length = measure[0]
        measure_quantity = measure[1]
        if quantity_in <= 0 and quantity_out <= 0:
            quantity_out = measure_quantity
        if width > 0:
            area = width * measure[0] * measure_quantity

    if area > 0:
        amount_in = area * price
        amount_out = 0.0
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
            amount_in=?,
            amount_out=?
        WHERE id=?
        """,
        (width, length, quantity_in, quantity_out, area, amount_in, amount_out, entry_id),
    )


@dataclass(frozen=True)
class Template:
    key: str
    name: str
    kind: str
    has_dimensions: bool = False
    has_serial: bool = False
    afiq_flow: bool = False


TEMPLATES: dict[str, Template] = {
    "purchase": Template("purchase", "Alış", "purchase", has_dimensions=True),
    "purchase_serial": Template("purchase_serial", "Alış + S/N", "purchase", has_dimensions=True, has_serial=True),
    "sale": Template("sale", "Satış", "sale"),
    "mixed": Template("mixed", "Alış + Satış", "mixed"),
    "afiq_sale": Template("afiq_sale", "Afiq Taleh tipli satış", "sale", afiq_flow=True),
}


def connect(path: Path = DB_PATH) -> sqlite3.Connection:
    con = sqlite3.connect(path)
    con.row_factory = sqlite3.Row
    con.execute("PRAGMA journal_mode=WAL")
    con.execute("PRAGMA synchronous=NORMAL")
    con.execute("PRAGMA busy_timeout=5000")
    con.execute("PRAGMA foreign_keys=ON")
    return con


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
    con.executescript(
        """
        CREATE TABLE IF NOT EXISTS parties (
            id INTEGER PRIMARY KEY,
            code TEXT UNIQUE,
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
            party_id INTEGER NOT NULL REFERENCES parties(id) ON DELETE CASCADE,
            new_debt REAL NOT NULL DEFAULT 0,
            old_debt REAL NOT NULL DEFAULT 0,
            total REAL NOT NULL DEFAULT 0,
            updated_at TEXT NOT NULL,
            UNIQUE(party_id)
        );

        CREATE TABLE IF NOT EXISTS daily_reports (
            id INTEGER PRIMARY KEY,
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
            name TEXT NOT NULL UNIQUE,
            category TEXT,
            unit TEXT,
            quantity REAL NOT NULL DEFAULT 0,
            last_price REAL NOT NULL DEFAULT 0,
            note TEXT,
            created_at TEXT NOT NULL,
            updated_at TEXT NOT NULL
        );

        CREATE INDEX IF NOT EXISTS idx_parties_code ON parties(code);
        CREATE INDEX IF NOT EXISTS idx_parties_name ON parties(name);
        CREATE INDEX IF NOT EXISTS idx_entries_party_date ON ledger_entries(party_id, entry_date);
        CREATE INDEX IF NOT EXISTS idx_entries_desc ON ledger_entries(description);
        CREATE INDEX IF NOT EXISTS idx_entries_serial ON ledger_entries(serial_no);
        CREATE INDEX IF NOT EXISTS idx_daily_balance ON daily_reports(balance);
        CREATE INDEX IF NOT EXISTS idx_products_name ON products(name);
        DELETE FROM history_notes
        WHERE rowid NOT IN (
            SELECT MIN(rowid)
            FROM history_notes
            GROUP BY source_cell, note
        );
        CREATE UNIQUE INDEX IF NOT EXISTS idx_history_unique_source ON history_notes(source_cell, note);
        """
    )
    con.commit()


def backup_db(path: Path = DB_PATH) -> Path | None:
    if not path.exists():
        return None
    backup_dir = path.parent / "backups"
    backup_dir.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    target = backup_dir / f"eoffice_{stamp}.db"
    shutil.copy2(path, target)
    return target


def next_code(con: sqlite3.Connection) -> str:
    nums: list[int] = []
    for row in con.execute("SELECT code FROM parties WHERE code LIKE '#%'"):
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
) -> int:
    template = TEMPLATES[template_key]
    now = datetime.now().isoformat(timespec="seconds")
    code = code or next_code(con)
    cur = con.execute(
        """
        INSERT INTO parties(code, name, template_key, kind, opening_balance, old_debt, note, created_at)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?)
        ON CONFLICT(code) DO UPDATE SET
            name=excluded.name,
            template_key=excluded.template_key,
            kind=excluded.kind,
            old_debt=MAX(parties.old_debt, excluded.old_debt),
            note=COALESCE(parties.note, excluded.note)
        RETURNING id
        """,
        (code, name, template_key, template.kind, opening_balance, old_debt, note, now),
    )
    return int(cur.fetchone()["id"])


def find_or_create_party(
    con: sqlite3.Connection,
    name: str,
    template_key: str,
    code: str | None = None,
    old_debt: float = 0,
    note: str | None = None,
) -> int:
    name = (name or "Adsız").strip()
    if code:
        row = con.execute("SELECT id FROM parties WHERE code=?", (code,)).fetchone()
        if row:
            return int(row["id"])
    row = con.execute("SELECT id FROM parties WHERE lower(name)=lower(?)", (name,)).fetchone()
    if row:
        return int(row["id"])
    return create_party(con, name, template_key, code=code, old_debt=old_debt, note=note)


def add_ledger_entry(con: sqlite3.Connection, **values) -> bool:
    now = datetime.now().isoformat(timespec="seconds")
    values.setdefault("created_at", now)
    cols = [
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
    data = [values.get(col) for col in cols]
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
    con.execute(
        """
        INSERT INTO ledger_entries(party_id, entry_date, description, amount_in, amount_out, source_sheet, source_row, source_hash, created_at)
        VALUES (?, ?, '', 0, 0, 'manual', 0, ?, ?)
        """,
        (party_id, today, source_hash, now),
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
        stored_value = float((value or "0").replace(",", "."))
    if field == "template_key" and stored_value not in TEMPLATES:
        reverse = {template.name.lower(): key for key, template in TEMPLATES.items()}
        stored_value = reverse.get(str(stored_value).lower(), stored_value)
        if stored_value not in TEMPLATES:
            raise ValueError("Şablon adı düzgün deyil")
        con.execute(
            "UPDATE parties SET template_key=?, kind=? WHERE id=?",
            (stored_value, TEMPLATES[str(stored_value)].kind, party_id),
        )
    else:
        con.execute(f"UPDATE parties SET {field}=? WHERE id=?", (stored_value, party_id))
    recompute_balances(con)


def upsert_product(
    con: sqlite3.Connection,
    name: str,
    quantity: float = 0,
    last_price: float = 0,
    unit: str | None = None,
    category: str | None = None,
    note: str | None = None,
) -> int | None:
    name = (name or "").strip()
    if not name:
        return None
    now = datetime.now().isoformat(timespec="seconds")
    cur = con.execute(
        """
        INSERT INTO products(name, category, unit, quantity, last_price, note, created_at, updated_at)
        VALUES (?, ?, ?, ?, ?, ?, ?, ?)
        ON CONFLICT(name) DO UPDATE SET
            quantity=products.quantity + excluded.quantity,
            last_price=CASE WHEN excluded.last_price != 0 THEN excluded.last_price ELSE products.last_price END,
            unit=COALESCE(excluded.unit, products.unit),
            category=COALESCE(excluded.category, products.category),
            note=COALESCE(excluded.note, products.note),
            updated_at=excluded.updated_at
        RETURNING id
        """,
        (name, category, unit, quantity, last_price, note, now, now),
    )
    product_id = cur.fetchone()["id"]
    con.commit()
    return int(product_id)


def search_products(con: sqlite3.Connection, query: str = "", limit: int = 300) -> list[sqlite3.Row]:
    q = f"%{query.strip()}%"
    return list(
        con.execute(
            """
            SELECT id, name, category, unit, quantity, last_price, note, updated_at
            FROM products
            WHERE ?='' OR name LIKE ? OR category LIKE ?
            ORDER BY id ASC, name
            LIMIT ?
            """,
            (query.strip(), q, q, limit),
        )
    )


def update_product_cell(con: sqlite3.Connection, product_id: int, field: str, value: str) -> None:
    allowed = {"name", "category", "unit", "quantity", "last_price", "note"}
    if field not in allowed:
        raise ValueError(f"{field} dəyişdirilə bilməz")
    stored_value: object = value.strip() or None
    if field in {"quantity", "last_price"}:
        stored_value = float((value or "0").replace(",", "."))
    con.execute(
        f"UPDATE products SET {field}=?, updated_at=? WHERE id=?",
        (stored_value, datetime.now().isoformat(timespec="seconds"), product_id),
    )
    con.commit()


def delete_ledger_entries(con: sqlite3.Connection, entry_ids: list[int]) -> None:
    if not entry_ids:
        return
    con.executemany("DELETE FROM ledger_entries WHERE id=?", [(entry_id,) for entry_id in entry_ids])
    recompute_balances(con)


def add_audit_log(con: sqlite3.Connection, party_id: int, message: str) -> None:
    now = datetime.now()
    source_cell = f"audit:{now.strftime('%Y%m%d%H%M%S%f')}"
    con.execute(
        """
        INSERT OR IGNORE INTO history_notes(party_id, note_date, note, source_sheet, source_cell, created_at)
        VALUES (?, ?, ?, 'audit', ?, ?)
        """,
        (party_id, now.date().isoformat(), message, source_cell, now.isoformat(timespec="seconds")),
    )


def delete_parties(con: sqlite3.Connection, party_ids: list[int]) -> None:
    if not party_ids:
        return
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


def clear_all_data(con: sqlite3.Connection) -> None:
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


def recompute_balances(con: sqlite3.Connection) -> None:
    now = datetime.now().isoformat(timespec="seconds")
    rows = con.execute(
        """
        SELECT p.id, p.old_debt,
               COALESCE(SUM(e.amount_out), 0) - COALESCE(SUM(e.amount_in), 0) AS new_debt
        FROM parties p
        LEFT JOIN ledger_entries e ON e.party_id=p.id
        GROUP BY p.id
        """
    ).fetchall()
    for row in rows:
        new_debt = float(row["new_debt"] or 0)
        old_debt = float(row["old_debt"] or 0)
        total = new_debt + old_debt
        con.execute(
            """
            INSERT INTO total_balances(party_id, new_debt, old_debt, total, updated_at)
            VALUES (?, ?, ?, ?, ?)
            ON CONFLICT(party_id) DO UPDATE SET
                new_debt=excluded.new_debt,
                old_debt=excluded.old_debt,
                total=excluded.total,
                updated_at=excluded.updated_at
            """,
            (row["id"], new_debt, old_debt, total, now),
        )
        con.execute(
            """
            INSERT INTO daily_reports(party_id, report_date, office_debt, region_debt, payment, balance, updated_at)
            VALUES (?, date('now'), ?, 0, 0, ?, ?)
            ON CONFLICT(party_id, report_date) DO UPDATE SET
                office_debt=excluded.office_debt,
                balance=excluded.office_debt + daily_reports.region_debt - daily_reports.payment,
                updated_at=excluded.updated_at
            """,
            (row["id"], new_debt, new_debt, now),
        )
    con.commit()


def dashboard_stats(con: sqlite3.Connection) -> dict[str, float]:
    row = con.execute(
        """
        SELECT
            COUNT(*) AS party_count,
            COALESCE(SUM(CASE WHEN total > 0 THEN total ELSE 0 END), 0) AS receivable,
            COALESCE(SUM(CASE WHEN total < 0 THEN total ELSE 0 END), 0) AS payable
        FROM total_balances
        """
    ).fetchone()
    entries = con.execute("SELECT COUNT(*) AS c FROM ledger_entries").fetchone()["c"]
    return {
        "party_count": float(row["party_count"] or 0),
        "receivable": float(row["receivable"] or 0),
        "payable": float(row["payable"] or 0),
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


def period_stats(con: sqlite3.Connection, period: str = "monthly") -> dict[str, float]:
    start = period_start(period)
    row = con.execute(
        """
        SELECT COUNT(*) AS entries,
               COALESCE(SUM(amount_in), 0) AS amount_in,
               COALESCE(SUM(amount_out), 0) AS amount_out,
               COALESCE(SUM(amount_out - amount_in), 0) AS net
        FROM ledger_entries
        WHERE COALESCE(entry_date, created_at) >= ?
        """,
        (start,),
    ).fetchone()
    return {
        "entries": float(row["entries"] or 0),
        "amount_in": float(row["amount_in"] or 0),
        "amount_out": float(row["amount_out"] or 0),
        "net": float(row["net"] or 0),
    }


def chart_series(con: sqlite3.Connection, period: str = "monthly") -> list[sqlite3.Row]:
    start = period_start(period)
    if period == "yearly":
        bucket = "substr(COALESCE(entry_date, created_at), 1, 7)"
    else:
        bucket = "substr(COALESCE(entry_date, created_at), 1, 10)"
    return list(
        con.execute(
            f"""
            SELECT {bucket} AS bucket,
                   COALESCE(SUM(amount_in), 0) AS amount_in,
                   COALESCE(SUM(amount_out), 0) AS amount_out,
                   COALESCE(SUM(amount_out - amount_in), 0) AS net
            FROM ledger_entries
            WHERE COALESCE(entry_date, created_at) >= ?
            GROUP BY bucket
            ORDER BY bucket
            LIMIT 90
            """,
            (start,),
        )
    )


def top_debtors(con: sqlite3.Connection, limit: int = 10) -> list[sqlite3.Row]:
    return list(
        con.execute(
            """
            SELECT p.code, p.name, p.template_key, tb.total
            FROM total_balances tb
            JOIN parties p ON p.id=tb.party_id
            ORDER BY tb.total DESC
            LIMIT ?
            """,
            (limit,),
        )
    )


def template_breakdown(con: sqlite3.Connection) -> list[sqlite3.Row]:
    return list(
        con.execute(
            """
            SELECT p.template_key, COUNT(*) AS party_count,
                   COALESCE(SUM(tb.total), 0) AS total
            FROM parties p
            LEFT JOIN total_balances tb ON tb.party_id=p.id
            GROUP BY p.template_key
            ORDER BY party_count DESC
            """
        )
    )


def search_parties(con: sqlite3.Connection, query: str = "", limit: int = 200, offset: int = 0) -> Iterable[sqlite3.Row]:
    q = f"%{query.strip()}%"
    return con.execute(
        """
        SELECT p.id, p.code, p.name, p.template_key, p.kind,
               COALESCE(tb.new_debt, 0) AS new_debt,
               COALESCE(tb.old_debt, p.old_debt, 0) AS old_debt,
               COALESCE(tb.total, p.old_debt, 0) AS total,
               (SELECT MAX(entry_date) FROM ledger_entries e WHERE e.party_id=p.id) AS last_entry_date
        FROM parties p
        LEFT JOIN total_balances tb ON tb.party_id=p.id
        WHERE ?='' OR p.name LIKE ? OR p.code LIKE ?
        ORDER BY ABS(COALESCE(tb.total, 0)) DESC, p.name
        LIMIT ? OFFSET ?
        """,
        (query.strip(), q, q, limit, offset),
    )


def ledger_for_party(con: sqlite3.Connection, party_id: int, limit: int = 500) -> Iterable[sqlite3.Row]:
    return con.execute(
        """
        SELECT id, entry_date, description, quantity_in, quantity_out, price,
               amount_in, amount_out, measure, serial_no, note, source_sheet, source_row
        FROM ledger_entries
        WHERE party_id=?
        ORDER BY entry_date ASC, id ASC
        LIMIT ?
        """,
        (party_id, limit),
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
            GROUP BY debt_date
            HAVING (amount_in + amount_out) > 0.001
            ORDER BY debt_date DESC
            LIMIT ?
            """,
            (party_id, limit),
        )
    )


def party_detail(con: sqlite3.Connection, party_id: int) -> sqlite3.Row | None:
    return con.execute(
        """
        SELECT p.id, p.code, p.name, p.template_key, p.kind, p.note,
               COALESCE(tb.new_debt, 0) AS new_debt,
               COALESCE(tb.old_debt, p.old_debt, 0) AS old_debt,
               COALESCE(tb.total, p.old_debt, 0) AS total,
               COALESCE(SUM(e.amount_in), 0) AS amount_in,
               COALESCE(SUM(e.amount_out), 0) AS amount_out,
               COUNT(e.id) AS entry_count,
               MAX(e.entry_date) AS last_entry_date
        FROM parties p
        LEFT JOIN total_balances tb ON tb.party_id=p.id
        LEFT JOIN ledger_entries e ON e.party_id=p.id
        WHERE p.id=?
        GROUP BY p.id
        """,
        (party_id,),
    ).fetchone()


def party_notes(con: sqlite3.Connection, party_id: int, limit: int = 500) -> list[sqlite3.Row]:
    return list(
        con.execute(
            """
            SELECT note_date, note, source_sheet, source_cell, created_at
            FROM history_notes
            WHERE party_id=?
            ORDER BY COALESCE(note_date, created_at) DESC, id DESC
            LIMIT ?
            """,
            (party_id, limit),
        )
    )


def daily_reports_for_party(con: sqlite3.Connection, party_id: int, limit: int = 365) -> list[sqlite3.Row]:
    return list(
        con.execute(
            """
            SELECT report_date, office_debt, region_debt, payment, balance, balance_note, updated_at
            FROM daily_reports
            WHERE party_id=?
            ORDER BY report_date DESC
            LIMIT ?
            """,
            (party_id, limit),
        )
    )


def report_rows(con: sqlite3.Connection, period: str = "daily", limit: int = 300) -> list[sqlite3.Row]:
    start = period_start(period)
    return list(
        con.execute(
            """
            SELECT p.code, p.name, p.template_key,
                   COALESCE(SUM(e.amount_in), 0) AS amount_in,
                   COALESCE(SUM(e.amount_out), 0) AS amount_out,
                   COALESCE(SUM(e.amount_out - e.amount_in), 0) AS net,
                   COALESCE(tb.total, 0) AS total
            FROM parties p
            LEFT JOIN ledger_entries e ON e.party_id=p.id AND COALESCE(e.entry_date, e.created_at) >= ?
            LEFT JOIN total_balances tb ON tb.party_id=p.id
            GROUP BY p.id
            HAVING amount_in != 0 OR amount_out != 0 OR ABS(total) > 0.001
            ORDER BY ABS(net) DESC, ABS(total) DESC
            LIMIT ?
            """,
            (start, limit),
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
    if field in numeric and stored_value is not None:
        stored_value = float(str(stored_value).replace(",", "."))
    con.execute(f"UPDATE ledger_entries SET {field}=? WHERE id=?", (stored_value, entry_id))
    if field == "description" and stored_value:
        row_for_product = con.execute(
            "SELECT quantity_in, quantity_out, price, measure FROM ledger_entries WHERE id=?",
            (entry_id,),
        ).fetchone()
        upsert_product(
            con,
            str(stored_value),
            quantity=float(row_for_product["quantity_in"] or row_for_product["quantity_out"] or 0) if row_for_product else 0,
            last_price=float(row_for_product["price"] or 0) if row_for_product else 0,
            unit=row_for_product["measure"] if row_for_product else None,
        )
    if field in {"description", "width", "length", "quantity_in", "quantity_out", "area", "price", "measure"}:
        _recompute_ledger_entry(con, entry_id)
    recompute_balances(con)
