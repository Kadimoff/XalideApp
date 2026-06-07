from __future__ import annotations

import hashlib
import re
import zipfile
import xml.etree.ElementTree as ET
from dataclasses import dataclass
from datetime import datetime, timedelta
from pathlib import Path

from .database import (
    TEMPLATES,
    add_ledger_entry,
    create_party,
    find_or_create_party,
    recompute_all_ledger_entries,
    recompute_balances,
    transaction,
)


NS = {"a": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
REL_NS = {"rel": "http://schemas.openxmlformats.org/package/2006/relationships"}
RID = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"


@dataclass
class ImportResult:
    rows_imported: int
    parties_imported: int
    notes_imported: int
    message: str


def _text(si: ET.Element) -> str:
    return "".join(t.text or "" for t in si.findall(".//a:t", NS))


def _col_row(ref: str) -> tuple[int, int]:
    match = re.match(r"([A-Z]+)(\d+)", ref)
    if not match:
        return 0, 0
    col = 0
    for char in match.group(1):
        col = col * 26 + ord(char) - 64
    return col, int(match.group(2))


def _excel_date(value) -> str | None:
    try:
        number = float(value)
    except (TypeError, ValueError):
        return None
    if not 30000 < number < 70000:
        return None
    return (datetime(1899, 12, 30) + timedelta(days=number)).date().isoformat()


def _num(value) -> float:
    if value is None or value == "":
        return 0.0
    try:
        return float(str(value).replace(",", "."))
    except ValueError:
        return 0.0


def _clean(value) -> str | None:
    if value is None:
        return None
    text = str(value).strip()
    return text or None


def _raw_cell(cell: ET.Element, shared_strings: list[str]) -> str | None:
    cell_type = cell.attrib.get("t")
    value = cell.find("a:v", NS)
    if cell_type == "s" and value is not None:
        idx = int(value.text or 0)
        return shared_strings[idx] if idx < len(shared_strings) else None
    if cell_type == "inlineStr":
        return "".join(t.text or "" for t in cell.findall(".//a:t", NS))
    if value is not None:
        return value.text
    return None


def _load_workbook(path: Path):
    archive = zipfile.ZipFile(path)
    shared_strings: list[str] = []
    if "xl/sharedStrings.xml" in archive.namelist():
        root = ET.fromstring(archive.read("xl/sharedStrings.xml"))
        shared_strings = [_text(si) for si in root.findall("a:si", NS)]

    workbook = ET.fromstring(archive.read("xl/workbook.xml"))
    rels = ET.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
    rid_to_target = {rel.attrib["Id"]: rel.attrib["Target"] for rel in rels.findall("rel:Relationship", REL_NS)}
    sheets: dict[str, str] = {}
    for sheet in workbook.findall(".//a:sheet", NS):
        target = rid_to_target[sheet.attrib[RID]]
        if not target.startswith("xl/"):
            target = "xl/" + target
        sheets[sheet.attrib["name"]] = target
    return archive, shared_strings, sheets


def _rows(archive: zipfile.ZipFile, target: str, shared_strings: list[str]):
    root = ET.fromstring(archive.read(target))
    result = []
    for row in root.findall(".//a:sheetData/a:row", NS):
        values: dict[int, str] = {}
        for cell in row.findall("a:c", NS):
            col, _ = _col_row(cell.attrib.get("r", ""))
            value = _raw_cell(cell, shared_strings)
            if value not in (None, ""):
                values[col] = value
        if values:
            result.append((int(row.attrib["r"]), values))
    return result


def _comments(archive: zipfile.ZipFile) -> list[tuple[str, str]]:
    notes: list[tuple[str, str]] = []
    for name in archive.namelist():
        if not name.startswith("xl/comments") or not name.endswith(".xml"):
            continue
        root = ET.fromstring(archive.read(name))
        for comment in root.findall(".//a:comment", NS):
            ref = comment.attrib.get("ref", "")
            text = "\n".join(t.text or "" for t in comment.findall(".//a:t", NS)).strip()
            if text:
                notes.append((ref, text.replace("Автор:\n", "").strip()))
    return notes


def _source_hash(sheet: str, row: int, values: dict[int, str]) -> str:
    payload = "|".join([sheet, str(row), *[f"{k}={values[k]}" for k in sorted(values)]])
    return hashlib.sha1(payload.encode("utf-8")).hexdigest()


def _company_source_hash(company_id: int, sheet: str, row: int, values: dict[int, str]) -> str:
    source_hash = _source_hash(sheet, row, values)
    return source_hash if company_id == 1 else f"c{company_id}:{source_hash}"


def _template_for_sheet(sheet: str) -> str:
    if sheet in {"Elman", "Prometal"}:
        return "purchase"
    if sheet == "Cavid Ofis":
        return "mixed"
    if sheet == "Afiq Taleh":
        return "sale"
    return "sale"


def _import_total(con, rows, company_id: int) -> int:
    count = 0
    for row_number, values in rows:
        if row_number < 4:
            continue
        code = _clean(values.get(2))
        name = _clean(values.get(3))
        if not code or not name or not code.startswith("#"):
            continue
        old_debt = _num(values.get(5))
        note = _clean(values.get(11))
        create_party(con, name=name, template_key="sale", code=code, old_debt=old_debt, note=note, company_id=company_id)
        count += 1
    return count


def _import_daily(con, rows, company_id: int) -> None:
    now = datetime.now().isoformat(timespec="seconds")
    report_date = datetime.now().date().isoformat()
    for row_number, values in rows:
        if row_number < 4:
            continue
        code = _clean(values.get(2))
        name = _clean(values.get(3))
        if not code or not name:
            continue
        party_id = find_or_create_party(con, name=name, template_key="sale", code=code, company_id=company_id)
        # Excel-də D sütunu adətən VLOOKUP formula-sıdır (TOTAL vərəqindən ofis borcu).
        # Formula nəticəsi boş/cached deyilsə, eyni məntiqi tətbiqdə ledger cəmlərindən çıxarırıq.
        office_debt = _num(values.get(4))
        if 4 not in values:
            debt_row = con.execute(
                """
                SELECT COALESCE(SUM(amount_out), 0) - COALESCE(SUM(amount_in), 0) AS debt
                FROM ledger_entries
                WHERE party_id=?
                  AND company_id=(SELECT company_id FROM parties WHERE id=?)
                """,
                (party_id, party_id),
            ).fetchone()
            office_debt = float(debt_row["debt"] or 0)
        region_debt = _num(values.get(5))
        payment = _num(values.get(6))
        balance = office_debt + region_debt - payment
        con.execute(
            """
            INSERT INTO daily_reports(company_id, party_id, report_date, office_debt, region_debt, payment, balance, balance_note, updated_at)
            VALUES ((SELECT company_id FROM parties WHERE id=?), ?, ?, ?, ?, ?, ?, ?, ?)
            ON CONFLICT(party_id, report_date) DO UPDATE SET
                company_id=excluded.company_id,
                office_debt=excluded.office_debt,
                region_debt=excluded.region_debt,
                payment=excluded.payment,
                balance=excluded.balance,
                balance_note=excluded.balance_note,
                updated_at=excluded.updated_at
            """,
            (party_id, party_id, report_date, office_debt, region_debt, payment, balance, _clean(values.get(8)), now),
        )


def _import_purchase_sheet(con, sheet: str, rows, company_id: int) -> int:
    count = 0
    last_date: str | None = None
    template = _template_for_sheet(sheet)
    for row_number, values in rows:
        if row_number < 3:
            continue
        entry_date = _excel_date(values.get(1)) or last_date
        if entry_date:
            last_date = entry_date
        customer = _clean(values.get(11))
        if not customer:
            customer = sheet
        party_id = find_or_create_party(con, customer, template_key=template, company_id=company_id)
        width = _num(values.get(3)) or None
        length = _num(values.get(4)) or None
        quantity = _num(values.get(5)) or None
        area = _num(values.get(6))
        if area == 0 and width and length and quantity:
            area = width * length * quantity
        price = _num(values.get(7)) or None
        amount_in = _num(values.get(8))
        amount_out = _num(values.get(9))
        if area and price:
            computed = area * price
            if amount_in == 0 and amount_out > 0:
                amount_out = computed
            elif amount_out == 0 and amount_in > 0:
                amount_in = computed
            elif amount_in == 0 and amount_out == 0:
                amount_in = computed
        ok = add_ledger_entry(
            con,
            party_id=party_id,
            entry_date=entry_date,
            description=_clean(values.get(2)),
            width=width,
            length=length,
            quantity_out=quantity,
            area=area,
            price=price,
            amount_in=amount_in,
            amount_out=amount_out,
            measure=_clean(values.get(10)),
            serial_no=_clean(values.get(12)),
            source_sheet=sheet,
            source_row=row_number,
            source_hash=_company_source_hash(company_id, sheet, row_number, values),
            company_id=company_id,
        )
        count += int(ok)
    return count


def _import_sale_sheet(con, sheet: str, rows, company_id: int) -> int:
    count = 0
    last_date: str | None = None
    template = _template_for_sheet(sheet)
    party_id = find_or_create_party(con, sheet, template_key=template, company_id=company_id)
    con.execute(
        "UPDATE parties SET template_key=?, kind=? WHERE id=?",
        (template, TEMPLATES[template].kind, party_id),
    )
    old_debt = 0.0
    if len(rows) > 1:
        old_debt = _num(rows[1][1].get(10))
        con.execute("UPDATE parties SET old_debt=? WHERE id=?", (old_debt, party_id))

    for row_number, values in rows:
        if row_number < 3:
            continue
        entry_date = _excel_date(values.get(1)) or last_date
        if entry_date:
            last_date = entry_date
        quantity_in = _num(values.get(3)) or None
        quantity_out = _num(values.get(4)) or None
        price = _num(values.get(5)) or None
        amount_in = _num(values.get(6))
        amount_out = _num(values.get(7))
        if amount_in == 0 and quantity_in and price:
            amount_in = quantity_in * price
        if amount_out == 0 and quantity_out and price:
            amount_out = quantity_out * price
        ok = add_ledger_entry(
            con,
            party_id=party_id,
            entry_date=entry_date,
            description=_clean(values.get(2)),
            quantity_in=quantity_in,
            quantity_out=quantity_out,
            price=price,
            amount_in=amount_in,
            amount_out=amount_out,
            note=_clean(values.get(8)),
            source_sheet=sheet,
            source_row=row_number,
            source_hash=_company_source_hash(company_id, sheet, row_number, values),
            company_id=company_id,
        )
        count += int(ok)
    return count


def import_workbook(con, path: Path, company_id: int = 1) -> ImportResult:
    archive, shared_strings, sheets = _load_workbook(path)
    rows_imported = 0
    parties_before = con.execute("SELECT COUNT(*) AS c FROM parties").fetchone()["c"]
    notes_imported = 0
    try:
        with transaction(con):
            if "TOTAL" in sheets:
                _import_total(con, _rows(archive, sheets["TOTAL"], shared_strings), company_id)
            for sheet in ("Elman", "Prometal"):
                if sheet in sheets:
                    rows_imported += _import_purchase_sheet(con, sheet, _rows(archive, sheets[sheet], shared_strings), company_id)
            for sheet in ("Afiq Taleh", "Cavid Ofis"):
                if sheet in sheets:
                    rows_imported += _import_sale_sheet(con, sheet, _rows(archive, sheets[sheet], shared_strings), company_id)
            if "Günlük hesabat əsas" in sheets:
                _import_daily(con, _rows(archive, sheets["Günlük hesabat əsas"], shared_strings), company_id)
            for ref, note in _comments(archive):
                source_cell = ref if company_id == 1 else f"c{company_id}:{ref}"
                cur = con.execute(
                    """
                    INSERT OR IGNORE INTO history_notes(company_id, note, source_cell, created_at)
                    VALUES (?, ?, ?, ?)
                    """,
                    (company_id, note, source_cell, datetime.now().isoformat(timespec="seconds")),
                )
                notes_imported += cur.rowcount
            con.execute(
                "INSERT INTO import_batches(file_name, imported_at, status, rows_imported) VALUES (?, ?, ?, ?)",
                (path.name, datetime.now().isoformat(timespec="seconds"), "success", rows_imported),
            )
        recompute_all_ledger_entries(con)
        # Əsas balans/daily yenidən hesablamaları transaction-dan kənarda edilir;
        # UI import worker connection-u dərhal bağladığı üçün bu mərhələni də persist et.
        con.commit()
    finally:
        archive.close()
    parties_after = con.execute("SELECT COUNT(*) AS c FROM parties").fetchone()["c"]
    return ImportResult(
        rows_imported=rows_imported,
        parties_imported=parties_after - parties_before,
        notes_imported=notes_imported,
        message=f"{rows_imported} əməliyyat, {parties_after - parties_before} yeni tərəf, {notes_imported} qeyd import edildi.",
    )
