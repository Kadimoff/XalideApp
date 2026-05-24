from pathlib import Path

from app.database import connect, dashboard_stats, init_db
from app.excel_importer import import_workbook
from app.paths import resource_path


def main() -> None:
    db_path = Path("smoke_test.db")
    if db_path.exists():
        db_path.unlink()
    wal = Path("smoke_test.db-wal")
    shm = Path("smoke_test.db-shm")
    if wal.exists():
        wal.unlink()
    if shm.exists():
        shm.unlink()

    con = connect(db_path)
    init_db(con)
    result = import_workbook(con, resource_path("Ofislər.xlsx"))
    stats = dashboard_stats(con)

    afiq = con.execute(
        """
        SELECT p.code, p.name, p.template_key, tb.new_debt, tb.total, d.office_debt, d.balance
        FROM parties p
        LEFT JOIN total_balances tb ON tb.party_id=p.id
        LEFT JOIN daily_reports d ON d.party_id=p.id
        WHERE p.name='Afiq Taleh'
        ORDER BY d.id DESC
        LIMIT 1
        """
    ).fetchone()
    assert afiq is not None, "Afiq Taleh import edilmədi"
    assert afiq["template_key"] == "afiq_sale", "Afiq Taleh şablonu səhvdir"
    assert abs(float(afiq["new_debt"]) - float(afiq["office_debt"])) < 0.01, "TOTAL -> Günlük hesabat axını səhvdir"
    assert stats["entries"] > 1000, "Əməliyyat importu çox azdır"

    print(result.message)
    print(f"parties={int(stats['party_count'])} entries={int(stats['entries'])}")
    print(
        "Afiq Taleh:",
        afiq["code"],
        afiq["template_key"],
        f"new_debt={afiq['new_debt']:.2f}",
        f"daily={afiq['office_debt']:.2f}",
    )


if __name__ == "__main__":
    main()
