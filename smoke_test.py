from pathlib import Path
import shutil
import tempfile

from app.database import (
    OFFICE_COMPANY_ID,
    REGION_COMPANY_ID,
    add_audit_log,
    add_ledger_entry,
    backup_db,
    cleanup_old_backups,
    combined_daily_report_rows,
    connect,
    create_empty_ledger_entry,
    create_party,
    dashboard_stats,
    delete_parties,
    delete_products,
    debt_entries_for_party_date,
    ensure_daily_backup,
    init_db,
    party_detail,
    product_usage_rows,
    period_stats,
    recompute_balances,
    report_rows,
    restore_db_from_backup,
    search_parties,
    search_products,
    chart_series,
    update_daily_report_cell,
    update_ledger_cell,
    upsert_product,
)
from app.excel_exporter import export_report_table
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
    # Import sonrası recompute nəticələrinin diskə yazıldığını yoxla (close/reopen).
    con.close()
    con = connect(db_path)
    stats = dashboard_stats(con)
    tb_count = con.execute("SELECT COUNT(*) AS c FROM total_balances").fetchone()["c"]
    assert tb_count > 0, "Import sonrası total_balances persist olmadı"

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
    assert afiq["template_key"] == "sale", "Afiq Taleh ümumi satış şablonuna keçməlidir"
    assert abs(float(afiq["new_debt"]) - float(afiq["office_debt"])) < 0.01, "TOTAL -> Günlük hesabat axını səhvdir"
    assert stats["entries"] > 1000, "Əməliyyat importu çox azdır"

    purchase_out = con.execute(
        """
        SELECT id, amount_out
        FROM ledger_entries
        WHERE source_sheet IN ('Elman', 'Prometal')
          AND COALESCE(amount_out, 0) > 0
        ORDER BY id
        LIMIT 1
        """
    ).fetchone()
    assert purchase_out is not None, "Alış sheet çıxış məbləği test datası tapılmadı"
    update_ledger_cell(con, int(purchase_out["id"]), "description", "Smoke alış çıxış qoruma")
    preserved_out = con.execute("SELECT amount_out FROM ledger_entries WHERE id=?", (purchase_out["id"],)).fetchone()["amount_out"]
    assert abs(float(preserved_out) - float(purchase_out["amount_out"])) < 0.01, "Alış sheet manual məbləğ çıxış sıfırlandı"

    sale_formula = con.execute(
        """
        SELECT id, quantity_in, quantity_out
        FROM ledger_entries
        WHERE source_sheet IN ('Afiq Taleh', 'Cavid Ofis')
          AND (COALESCE(quantity_in, 0) > 0 OR COALESCE(quantity_out, 0) > 0)
        ORDER BY id
        LIMIT 1
        """
    ).fetchone()
    assert sale_formula is not None, "Satış sheet formula test datası tapılmadı"
    update_ledger_cell(con, int(sale_formula["id"]), "price", "2")
    recalculated = con.execute(
        "SELECT amount_in, amount_out FROM ledger_entries WHERE id=?", (sale_formula["id"],)
    ).fetchone()
    assert abs(float(recalculated["amount_in"] or 0) - float(sale_formula["quantity_in"] or 0) * 2) < 0.01, "Satış giriş məbləği formula ilə yenilənmədi"
    assert abs(float(recalculated["amount_out"] or 0) - float(sale_formula["quantity_out"] or 0) * 2) < 0.01, "Satış çıxış məbləği formula ilə yenilənmədi"

    area_sale_id = create_party(con, name="Smoke Area Sale", template_key="sale", old_debt=0)
    added = add_ledger_entry(
        con,
        party_id=area_sale_id,
        entry_date="2026-01-01",
        description="Area sale",
        area=10,
        price=5,
        amount_in=0,
        amount_out=50,
        source_sheet="Afiq Taleh",
        source_row=999001,
        source_hash="smoke:area-sale:1",
    )
    assert added, "Area sale test əməliyyatı yaradıla bilmədi"
    area_sale_entry = con.execute(
        "SELECT id FROM ledger_entries WHERE source_hash='smoke:area-sale:1'"
    ).fetchone()
    update_ledger_cell(con, int(area_sale_entry["id"]), "price", "6")
    area_recalc = con.execute(
        "SELECT amount_in, amount_out FROM ledger_entries WHERE id=?",
        (int(area_sale_entry["id"]),),
    ).fetchone()
    assert abs(float(area_recalc["amount_in"] or 0) - 0) < 0.01, "Area satışda giriş yanlış hesablandı"
    assert abs(float(area_recalc["amount_out"] or 0) - 60) < 0.01, "Area satışda çıxış məbləği yenilənmədi"

    manual_id = create_party(con, name="Smoke Manual", template_key="sale", old_debt=100)
    recompute_balances(con)
    manual_total = con.execute("SELECT total FROM total_balances WHERE party_id=?", (manual_id,)).fetchone()["total"]
    assert abs(float(manual_total) - 100) < 0.01, "Manual old_debt iki dəfə hesablandı"

    entry_id = create_empty_ledger_entry(con, manual_id)
    try:
        update_ledger_cell(con, entry_id, "price", "abc")
        raise AssertionError("Yanlış rəqəm qəbul edildi")
    except ValueError:
        pass
    try:
        update_ledger_cell(con, entry_id, "entry_date", "tarix deyil")
        raise AssertionError("Yanlış tarix qəbul edildi")
    except ValueError:
        pass

    report_date = con.execute("SELECT report_date FROM daily_reports WHERE party_id=? LIMIT 1", (manual_id,)).fetchone()["report_date"]
    update_daily_report_cell(con, manual_id, report_date, "region_debt", "25")
    update_daily_report_cell(con, manual_id, report_date, "payment", "10")
    daily = con.execute(
        "SELECT office_debt, region_debt, payment, balance FROM daily_reports WHERE party_id=? AND report_date=?",
        (manual_id, report_date),
    ).fetchone()
    expected_balance = float(daily["office_debt"] or 0) + 25 - 10
    assert abs(float(daily["balance"]) - expected_balance) < 0.01, "Günlük hesabat balansı səhv yeniləndi"
    try:
        update_daily_report_cell(con, manual_id, report_date, "payment", "abc")
        raise AssertionError("Yanlış günlük hesabat rəqəmi qəbul edildi")
    except ValueError:
        pass

    add_audit_log(con, manual_id, "Smoke audit")
    con.close()
    con = connect(db_path)
    audit_count = con.execute("SELECT COUNT(*) AS c FROM history_notes WHERE party_id=? AND source_sheet='audit'", (manual_id,)).fetchone()["c"]
    assert audit_count == 1, "Audit log qalıcı yazılmadı"

    product_id = upsert_product(con, "Smoke Product")
    delete_products(con, [product_id])
    con.close()
    con = connect(db_path)
    product_count = con.execute("SELECT COUNT(*) AS c FROM products WHERE id=?", (product_id,)).fetchone()["c"]
    assert product_count == 0, "Məhsul silinməsi qalıcı deyil"

    delete_parties(con, [manual_id])
    con.close()
    con = connect(db_path)
    party_count = con.execute("SELECT COUNT(*) AS c FROM parties WHERE id=?", (manual_id,)).fetchone()["c"]
    assert party_count == 0, "Müştəri silinməsi qalıcı deyil"

    sample_product = con.execute(
        "SELECT description FROM ledger_entries WHERE description IS NOT NULL AND trim(description) != '' LIMIT 1"
    ).fetchone()["description"]
    sample_product_id = upsert_product(con, sample_product)
    products = search_products(con, sample_product, limit=5)
    assert products and int(products[0]["usage_count"] or 0) > 0, "Məhsul hərəkət sayı hesablanmadı"
    usage = product_usage_rows(con, sample_product)
    assert usage, "Məhsul tarixçəsi tapılmadı"
    delete_products(con, [sample_product_id])

    afiq_date = con.execute(
        "SELECT entry_date FROM ledger_entries e JOIN parties p ON p.id=e.party_id WHERE p.name='Afiq Taleh' AND entry_date IS NOT NULL LIMIT 1"
    ).fetchone()["entry_date"]
    debt_details = debt_entries_for_party_date(con, int(con.execute("SELECT id FROM parties WHERE name='Afiq Taleh'").fetchone()["id"]), afiq_date)
    assert debt_details, "Tarix üzrə borc detalları tapılmadı"
    exported = export_report_table(["Məhsul", "Məbləğ"], [[debt_details[0]["description"] or "", f"{float(debt_details[0]['amount_out'] or 0):,.2f}"]], "Smoke tarix")
    assert exported.exists(), "Tarix üzrə export yaradılmadı"

    formula_party_id = create_party(con, name="Smoke Formula", template_key="purchase", old_debt=0, company_id=OFFICE_COMPANY_ID)
    formula_entry_id = create_empty_ledger_entry(con, formula_party_id)
    update_ledger_cell(con, formula_entry_id, "width", "3")
    update_ledger_cell(con, formula_entry_id, "length", "5")
    update_ledger_cell(con, formula_entry_id, "quantity_in", "2")
    update_ledger_cell(con, formula_entry_id, "price", "10")
    formula_row = con.execute("SELECT area, measure, amount_in, amount_out FROM ledger_entries WHERE id=?", (formula_entry_id,)).fetchone()
    assert abs(float(formula_row["area"] or 0) - 30) < 0.01, "En*uzun*say kvm hesabı səhvdir"
    assert formula_row["measure"] == "3*5", "Ölçü sütunu en*uzunluq formatında deyil"
    assert abs(float(formula_row["amount_in"] or 0) - 300) < 0.01, "Kvm*qiymət məbləğ girişə yazılmadı"
    assert abs(float(formula_row["amount_out"] or 0)) < 0.01, "Alış formulunda çıxış məbləği yanlış doldu"
    update_ledger_cell(con, formula_entry_id, "width", "4")
    formula_row = con.execute("SELECT area, measure, amount_in, amount_out FROM ledger_entries WHERE id=?", (formula_entry_id,)).fetchone()
    assert abs(float(formula_row["area"] or 0) - 40) < 0.01, "En dəyişəndə KVm auto yenilənmədi"
    assert formula_row["measure"] == "4*5", "En dəyişəndə ölçü sütunu yenilənmədi"
    assert abs(float(formula_row["amount_in"] or 0) - 400) < 0.01, "En dəyişəndə məbləğ auto yenilənmədi"
    update_ledger_cell(con, formula_entry_id, "length", "6")
    formula_row = con.execute("SELECT area, measure, amount_in, amount_out FROM ledger_entries WHERE id=?", (formula_entry_id,)).fetchone()
    assert abs(float(formula_row["area"] or 0) - 48) < 0.01, "Uzunluq dəyişəndə KVm auto yenilənmədi"
    assert formula_row["measure"] == "4*6", "Uzunluq dəyişəndə ölçü sütunu yenilənmədi"
    assert abs(float(formula_row["amount_in"] or 0) - 480) < 0.01, "Uzunluq dəyişəndə məbləğ auto yenilənmədi"
    auto_width_cases = [
        ("D/L panel", 1.25),
        ("prof list", 1.14),
        ("Sayding mərmər ağ", 0.3),
    ]
    for idx, (description, expected_width) in enumerate(auto_width_cases, 1):
        auto_entry_id = create_empty_ledger_entry(con, formula_party_id)
        update_ledger_cell(con, auto_entry_id, "description", description)
        update_ledger_cell(con, auto_entry_id, "length", "2")
        update_ledger_cell(con, auto_entry_id, "quantity_in", "3")
        update_ledger_cell(con, auto_entry_id, "price", "10")
        auto_row = con.execute(
            "SELECT width, area, amount_in FROM ledger_entries WHERE id=?",
            (auto_entry_id,),
        ).fetchone()
        expected_area = expected_width * 2 * 3
        assert abs(float(auto_row["width"] or 0) - expected_width) < 0.001, f"Auto En qaydası işləmədi: {description}"
        assert abs(float(auto_row["area"] or 0) - expected_area) < 0.01, f"Auto En ilə KVm səhvdir: {description}"
        assert abs(float(auto_row["amount_in"] or 0) - expected_area * 10) < 0.01, f"Auto En ilə məbləğ səhvdir: {description}"

    region_party_id = create_party(con, name="Smoke Formula", template_key="sale", code="#SMOKE1", old_debt=0, company_id=REGION_COMPANY_ID)
    office_party_id = create_party(con, name="Smoke Formula", template_key="sale", code="#SMOKE1", old_debt=0, company_id=OFFICE_COMPANY_ID)
    assert region_party_id != office_party_id, "Eyni kod ofis və rayon şirkətlərində ayrı müştəri yaratmalıdır"
    add_ledger_entry(con, party_id=office_party_id, entry_date="2026-01-02", description="Office debt", quantity_out=1, price=100, amount_out=100, source_sheet="smoke", source_row=900001, source_hash="smoke:office-company")
    add_ledger_entry(con, party_id=region_party_id, entry_date="2026-01-02", description="Region debt", quantity_out=1, price=50, amount_out=50, source_sheet="smoke", source_row=900002, source_hash="smoke:region-company", company_id=REGION_COMPANY_ID)
    recompute_balances(con)
    office_detail = party_detail(con, office_party_id)
    region_detail = party_detail(con, region_party_id)
    assert abs(float(office_detail["amount_out"] or 0) - 100) < 0.01, "Ofis müştəri yekun aldıqları səhvdir"
    assert abs(float(region_detail["amount_out"] or 0) - 50) < 0.01, "Rayon müştəri yekun aldıqları səhvdir"
    combined = [row for row in combined_daily_report_rows(con, limit=1000) if row["code"] == "#SMOKE1"]
    assert combined, "Ofis+Rayon günlük hesabat sətri yaranmadı"
    assert abs(float(combined[0]["office_debt"] or 0) - 100) < 0.01, "Hesabat ofis borcu səhvdir"
    assert abs(float(combined[0]["region_debt"] or 0) - 50) < 0.01, "Hesabat rayon borcu səhvdir"
    assert abs(float(combined[0]["balance"] or 0) - 150) < 0.01, "Hesabat qalıq hesabı səhvdir"
    office_period = period_stats(con, "all", OFFICE_COMPANY_ID)
    region_period = period_stats(con, "all", REGION_COMPANY_ID)
    assert float(office_period["amount_out"] or 0) >= 100, "Ofis period statistikası ofis əməliyyatını görmədi"
    assert abs(float(region_period["amount_out"] or 0) - 50) < 0.01, "Rayon period statistikası ofis datası ilə qarışdı"
    assert [row for row in report_rows(con, "all", limit=1000, company_id=REGION_COMPANY_ID) if row["code"] == "#SMOKE1"], "Rayon period hesabatı rayon müştərisini göstərmədi"
    assert not [row for row in report_rows(con, "all", limit=1000, company_id=REGION_COMPANY_ID) if row["code"] == office_detail["code"] and float(row["amount_out"] or 0) >= 100], "Rayon period hesabatı ofis əməliyyatını göstərdi"
    region_series = chart_series(con, "all", REGION_COMPANY_ID)
    assert any(abs(float(row["amount_out"] or 0) - 50) < 0.01 for row in region_series), "Rayon chart period datası səhvdir"
    con.commit()
    region_import = import_workbook(con, resource_path("Ofislər.xlsx"), company_id=REGION_COMPANY_ID)
    assert region_import.rows_imported > 1000, "Rayon importu Ofis source_hash-lərinə görə skip edildi"
    office_names = {row["name"] for row in search_parties(con, "", limit=1000, company_id=OFFICE_COMPANY_ID)}
    region_names = {row["name"] for row in search_parties(con, "", limit=1000, company_id=REGION_COMPANY_ID)}
    assert "Afiq Taleh" in office_names and "Afiq Taleh" in region_names, "Eyni müştəri Ofis/Rayon üzrə ayrı saxlanmadı"
    assert len(region_names) > 400, "Rayon müştəri siyahısı ayrıca dolmadı"
    assert not [row for row in report_rows(con, "monthly", limit=1000, company_id=REGION_COMPANY_ID) if row["name"] == "Smoke Formula" and float(row["amount_out"] or 0) >= 100], "Rayon period hesabatı Ofis test əməliyyatını qarışdırdı"
    upsert_product(con, "Smoke Shared Product", company_id=OFFICE_COMPANY_ID)
    upsert_product(con, "Smoke Shared Product", company_id=REGION_COMPANY_ID)
    assert len(search_products(con, "Smoke Shared Product", company_id=OFFICE_COMPANY_ID)) == 1, "Ofis məhsul kataloqu ayrılmadı"
    assert len(search_products(con, "Smoke Shared Product", company_id=REGION_COMPANY_ID)) == 1, "Rayon məhsul kataloqu ayrılmadı"

    con.close()
    with tempfile.TemporaryDirectory() as temp_dir:
        temp_db = Path(temp_dir) / "smoke_test.db"
        shutil.copy2(db_path, temp_db)
        first_auto = ensure_daily_backup(temp_db)
        second_auto = ensure_daily_backup(temp_db)
        assert first_auto is not None, "Günlük avtomatik backup yaradılmadı"
        assert second_auto is None, "Eyni gündə ikinci avtomatik backup yaradıldı"
        manual_backup = backup_db(temp_db, label="smoke")
        assert manual_backup is not None and manual_backup.exists(), "Manual backup yaradılmadı"
        old_backup = temp_db.parent / "backups" / "eoffice_auto_2000-01-01_00-00-00.db"
        old_backup.write_bytes(b"old")
        cleanup_old_backups(temp_db, retention_days=30)
        assert not old_backup.exists(), "Köhnə avtomatik backup təmizlənmədi"

        restore_db_from_backup(manual_backup, temp_db)
        restored = connect(temp_db)
        restored_stats = dashboard_stats(restored)
        assert restored_stats["entries"] > 1000, "Restore sonrası data tutarsızdır"
        restored.close()

        stress_db = Path(temp_dir) / "stress.db"
        shutil.copy2(db_path, stress_db)
        stress = connect(stress_db)
        for copy_idx in range(3):
            stress.execute(
                """
                INSERT INTO ledger_entries(
                    party_id, entry_date, description, width, length, quantity_in, quantity_out,
                    area, price, amount_in, amount_out, measure, serial_no, note,
                    source_sheet, source_row, source_hash, created_at
                )
                SELECT party_id, entry_date, description, width, length, quantity_in, quantity_out,
                       area, price, amount_in, amount_out, measure, serial_no, note,
                       'stress', source_row, 'stress:' || ? || ':' || id, created_at
                FROM ledger_entries
                """,
                (copy_idx,),
            )
        stress.commit()
        recompute_balances(stress)
        assert dashboard_stats(stress)["entries"] > stats["entries"], "Stress data yaradılmadı"
        assert list(search_parties(stress, "", limit=20)), "Stress search nəticə vermədi"
        assert report_rows(stress, "monthly", limit=20) is not None, "Stress report sorğusu alınmadı"
        stress.close()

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
