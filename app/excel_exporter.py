from __future__ import annotations

import html
import shutil
import zipfile
from datetime import datetime
from pathlib import Path

from .paths import resource_path, runtime_subdir

# ---------------------------------------------------------------------------
# Styles XML for the styled workbook
# Style indices used in _sheet_xml_styled:
#   0 = normal text (border)
#   1 = header  (dark-blue bg, white bold, centred, wrap)
#   2 = alt-row text (light-blue bg, border)
#   3 = number, white bg   (#,##0.00, right-aligned, border)
#   4 = number, alt-row    (#,##0.00, right-aligned, light-blue bg, border)
#   5 = bold number total  (#,##0.00, right-aligned, bold, border)
# ---------------------------------------------------------------------------
_STYLES_XML = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
    # custom number format
    '<numFmts count="1">'
    '<numFmt numFmtId="164" formatCode="#,##0.00"/>'
    "</numFmts>"
    # fonts
    '<fonts count="3">'
    "<font><sz val=\"11\"/><name val=\"Calibri\"/></font>"
    "<font><b/><sz val=\"11\"/><color rgb=\"FFFFFFFF\"/><name val=\"Calibri\"/></font>"
    "<font><b/><sz val=\"11\"/><name val=\"Calibri\"/></font>"
    "</fonts>"
    # fills (0=none, 1=gray125 required, 2=dark header, 3=light alt-row)
    '<fills count="4">'
    "<fill><patternFill patternType=\"none\"/></fill>"
    "<fill><patternFill patternType=\"gray125\"/></fill>"
    "<fill><patternFill patternType=\"solid\"><fgColor rgb=\"FF1E3A5F\"/></patternFill></fill>"
    "<fill><patternFill patternType=\"solid\"><fgColor rgb=\"FFF0F9FF\"/></patternFill></fill>"
    "</fills>"
    # borders
    '<borders count="2">'
    "<border><left/><right/><top/><bottom/><diagonal/></border>"
    "<border>"
    "<left style=\"thin\"><color rgb=\"FFD9E3EE\"/></left>"
    "<right style=\"thin\"><color rgb=\"FFD9E3EE\"/></right>"
    "<top style=\"thin\"><color rgb=\"FFD9E3EE\"/></top>"
    "<bottom style=\"thin\"><color rgb=\"FFD9E3EE\"/></bottom>"
    "<diagonal/>"
    "</border>"
    "</borders>"
    '<cellStyleXfs count="1">'
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>'
    "</cellStyleXfs>"
    '<cellXfs count="6">'
    # 0 normal text
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1"/>'
    # 1 header
    '<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0"'
    ' applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">'
    '<alignment horizontal="center" vertical="center" wrapText="1"/></xf>'
    # 2 alt-row text
    '<xf numFmtId="0" fontId="0" fillId="3" borderId="1" xfId="0"'
    ' applyFill="1" applyBorder="1"/>'
    # 3 number
    '<xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0"'
    ' applyNumberFormat="1" applyBorder="1" applyAlignment="1">'
    '<alignment horizontal="right"/></xf>'
    # 4 alt-row number
    '<xf numFmtId="164" fontId="0" fillId="3" borderId="1" xfId="0"'
    ' applyNumberFormat="1" applyFill="1" applyBorder="1" applyAlignment="1">'
    '<alignment horizontal="right"/></xf>'
    # 5 bold total number
    '<xf numFmtId="164" fontId="2" fillId="0" borderId="1" xfId="0"'
    ' applyFont="1" applyNumberFormat="1" applyBorder="1" applyAlignment="1">'
    '<alignment horizontal="right"/></xf>'
    "</cellXfs>"
    '<cellStyles count="1">'
    '<cellStyle name="Normal" xfId="0" builtinId="0"/>'
    "</cellStyles>"
    "</styleSheet>"
)


def _display_date(value) -> str:
    if value in (None, ""):
        return ""
    text = str(value).strip()
    for fmt in ("%Y-%m-%dT%H:%M:%S", "%Y-%m-%d %H:%M:%S", "%Y-%m-%d", "%d.%m.%Y", "%d.%m.%y"):
        try:
            return datetime.strptime(text[:19] if "T" in text or " " in text else text, fmt).strftime("%d.%m.%Y")
        except ValueError:
            continue
    return text


def _cell_ref(col: int, row: int) -> str:
    letters = ""
    while col:
        col, rem = divmod(col - 1, 26)
        letters = chr(65 + rem) + letters
    return f"{letters}{row}"


def _calc_col_widths(headers: list[str], rows: list[list[object]], number_cols: set[int]) -> list[float]:
    """Return optimal column widths (in Excel character units) for each column."""
    n = len(headers)
    widths = [float(len(str(h)) + 2) for h in headers]
    for row in rows[:300]:
        for c, val in enumerate(row[:n]):
            if val is None:
                continue
            length = len(str(val))
            if length + 2 > widths[c]:
                widths[c] = float(length + 2)
    result = []
    for c, w in enumerate(widths):
        if c in number_cols:
            w = max(w, 12.0)  # numbers need room for formatting
        result.append(min(max(w * 1.05, 6.0), 60.0))
    return result


def _sheet_xml(rows: list[list[object]]) -> str:
    """Plain (unstyled) sheet XML — kept for backward compatibility."""
    body = []
    for r, row in enumerate(rows, 1):
        cells = []
        for c, value in enumerate(row, 1):
            if value is None:
                continue
            ref = _cell_ref(c, r)
            if isinstance(value, (int, float)) and not isinstance(value, bool):
                cells.append(f'<c r="{ref}"><v>{value}</v></c>')
            else:
                text = html.escape(str(value))
                cells.append(f'<c r="{ref}" t="inlineStr"><is><t>{text}</t></is></c>')
        body.append(f'<row r="{r}">{"".join(cells)}</row>')
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        f'<sheetData>{"".join(body)}</sheetData>'
        "</worksheet>"
    )


def _sheet_xml_styled(
    headers: list[str],
    rows: list[list[object]],
    number_cols: set[int],
    freeze_row: bool = True,
) -> str:
    """Styled sheet: header row, alternating rows, borders, auto-fit column widths."""
    col_widths = _calc_col_widths(headers, rows, number_cols)
    n = len(headers)

    # <cols> block
    cols_parts = []
    for c, w in enumerate(col_widths, 1):
        cols_parts.append(f'<col min="{c}" max="{c}" width="{w:.2f}" customWidth="1"/>')
    cols_xml = "".join(cols_parts)

    body = []

    # Header row
    hcells = []
    for c, h in enumerate(headers, 1):
        ref = _cell_ref(c, 1)
        text = html.escape(str(h or ""))
        hcells.append(f'<c r="{ref}" s="1" t="inlineStr"><is><t>{text}</t></is></c>')
    body.append(f'<row r="1" ht="22" customHeight="1">{"".join(hcells)}</row>')

    # Data rows
    for r, row_data in enumerate(rows, 2):
        is_alt = (r % 2 == 0)
        cells = []
        for c_idx, value in enumerate(row_data[:n]):
            col_1based = c_idx + 1
            ref = _cell_ref(col_1based, r)
            is_num = c_idx in number_cols

            if is_num and value not in (None, "", "—"):
                # Try to coerce to float
                raw = value
                if isinstance(raw, str):
                    try:
                        raw = float(str(raw).replace(",", "").replace(" ", ""))
                    except ValueError:
                        raw = None
                if isinstance(raw, (int, float)) and not isinstance(raw, bool):
                    style = "4" if is_alt else "3"
                    cells.append(f'<c r="{ref}" s="{style}"><v>{raw}</v></c>')
                    continue

            # String cell
            style = "2" if is_alt else "0"
            if value is None or value == "":
                cells.append(f'<c r="{ref}" s="{style}"/>')
            else:
                text = html.escape(str(value))
                cells.append(f'<c r="{ref}" s="{style}" t="inlineStr"><is><t>{text}</t></is></c>')
        body.append(f'<row r="{r}" ht="18">{"".join(cells)}</row>')

    freeze_xml = ""
    if freeze_row:
        freeze_xml = (
            '<sheetViews><sheetView workbookViewId="0">'
            '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
            '</sheetView></sheetViews>'
        )

    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        f'{freeze_xml}'
        '<sheetFormatPr defaultRowHeight="18"/>'
        f'<cols>{cols_xml}</cols>'
        f'<sheetData>{"".join(body)}</sheetData>'
        '<pageSetup orientation="landscape" fitToPage="1" fitToWidth="1" fitToHeight="0"/>'
        '</worksheet>'
    )


def _write_workbook_zip(
    path: Path,
    sheets: list[tuple[str, str]],  # (sheet_name, sheet_xml_content)
    styled: bool = False,
) -> None:
    """Write an xlsx zip from pre-rendered sheet XML strings."""
    n = len(sheets)
    workbook_sheets = "".join(
        f'<sheet name="{html.escape(name)}" sheetId="{i}" r:id="rId{i}"/>'
        for i, (name, _) in enumerate(sheets, 1)
    )
    workbook_rels = "".join(
        f'<Relationship Id="rId{i}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"'
        f' Target="worksheets/sheet{i}.xml"/>'
        for i in range(1, n + 1)
    )
    overrides = "".join(
        f'<Override PartName="/xl/worksheets/sheet{i}.xml"'
        ' ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        for i in range(1, n + 1)
    )
    styles_override = (
        '<Override PartName="/xl/styles.xml"'
        ' ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        if styled else ""
    )
    styles_rel = (
        '<Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles"'
        ' Target="styles.xml"/>'
        if styled else ""
    )

    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(
            "[Content_Types].xml",
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/xl/workbook.xml"'
            ' ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
            f'{overrides}{styles_override}'
            "</Types>",
        )
        zf.writestr(
            "_rels/.rels",
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"'
            ' Target="xl/workbook.xml"/>'
            "</Relationships>",
        )
        zf.writestr(
            "xl/workbook.xml",
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
            ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            f"<sheets>{workbook_sheets}</sheets></workbook>",
        )
        zf.writestr(
            "xl/_rels/workbook.xml.rels",
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            f'{workbook_rels}{styles_rel}'
            "</Relationships>",
        )
        if styled:
            zf.writestr("xl/styles.xml", _STYLES_XML)
        for i, (_, sheet_xml) in enumerate(sheets, 1):
            zf.writestr(f"xl/worksheets/sheet{i}.xml", sheet_xml)


# ---------------------------------------------------------------------------
# Public API
# ---------------------------------------------------------------------------

def export_report_table(headers: list[str], rows: list[list[str]], label: str = "Hesabat") -> Path:
    output_dir = runtime_subdir("exports")
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    safe_label = label.replace("/", "_").replace("\\", "_")
    path = output_dir / f"hesabat_{safe_label}_{stamp}.xlsx"
    # detect number columns from first data row
    number_cols: set[int] = set()
    if rows:
        for c, val in enumerate(rows[0]):
            if isinstance(val, (int, float)) and not isinstance(val, bool):
                number_cols.add(c)
            elif isinstance(val, str):
                try:
                    float(val.replace(",", "").replace(" ", ""))
                    number_cols.add(c)
                except ValueError:
                    pass
    sheet_xml = _sheet_xml_styled(headers, rows, number_cols)
    _write_workbook_zip(path, [(label, sheet_xml)], styled=True)
    return path


def export_workbook(con, output_dir: Path | None = None, party_id: int | None = None) -> Path:
    """Plain (unstyled) full-workbook export — kept for backward compatibility."""
    output_dir = output_dir or runtime_subdir("exports")
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    path = output_dir / f"eoffice_export_{stamp}.xlsx"

    raw_sheets: list[tuple[str, list[list[object]]]] = []

    total_rows: list[list[object]] = [["Kod", "Ad", "Şablon", "Yeni borc", "Köhnə borc", "Cəmi"]]
    for row in con.execute(
        "SELECT p.code, p.name, p.template_key, tb.new_debt, tb.old_debt, tb.total"
        " FROM parties p LEFT JOIN total_balances tb ON tb.party_id=p.id ORDER BY p.code"
    ):
        total_rows.append([row["code"], row["name"], row["template_key"], row["new_debt"], row["old_debt"], row["total"]])
    raw_sheets.append(("TOTAL", total_rows))

    daily_rows: list[list[object]] = [["Kod", "Ad", "Ofis/Borcu", "Rayon/Borcu", "Ödəniş", "Qalıq", "Qalıq tarixi"]]
    for row in con.execute(
        "SELECT p.code, p.name, d.office_debt, d.region_debt, d.payment, d.balance, d.balance_note"
        " FROM daily_reports d JOIN parties p ON p.id=d.party_id ORDER BY ABS(d.balance) DESC"
    ):
        daily_rows.append(
            [row["code"], row["name"], row["office_debt"], row["region_debt"], row["payment"], row["balance"], row["balance_note"]]
        )
    raw_sheets.append(("Gündəlik hesabat", daily_rows))

    where = "WHERE e.party_id=?" if party_id is not None else ""
    params: tuple[object, ...] = (party_id,) if party_id is not None else ()
    entry_rows: list[list[object]] = [
        ["Tarix", "Kod", "Ad", "Məhsul", "Giriş", "Çıxış", "Qiymət", "Məbləğ giriş", "Məbləğ çıxış", "Ölçü", "S/N", "Qeyd"]
    ]
    for row in con.execute(
        f"SELECT e.entry_date, p.code, p.name, e.description, e.quantity_in, e.quantity_out, e.price,"
        " e.amount_in, e.amount_out, e.measure, e.serial_no, e.note"
        " FROM ledger_entries e LEFT JOIN parties p ON p.id=e.party_id"
        f" {where} ORDER BY e.entry_date, e.id",
        params,
    ):
        entry_rows.append(
            [_display_date(row["entry_date"]), row["code"], row["name"], row["description"],
             row["quantity_in"], row["quantity_out"], row["price"],
             row["amount_in"], row["amount_out"], row["measure"], row["serial_no"], row["note"]]
        )
    raw_sheets.append(("Əməliyyatlar", entry_rows))

    if party_id is not None:
        party = con.execute("SELECT code, name FROM parties WHERE id=?", (party_id,)).fetchone()
        if party:
            raw_sheets.append(("Müştəri", [["Kod", party["code"]], ["Ad", party["name"]]]))

    sheets = [(name, _sheet_xml(rows)) for name, rows in raw_sheets]
    _write_workbook_zip(path, sheets, styled=False)
    return path


def export_styled_workbook(con, output_dir: Path | None = None, party_id: int | None = None) -> Path:
    """Styled full-workbook export with headers, borders, alternating rows, column widths."""
    output_dir = output_dir or runtime_subdir("exports")
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    path = output_dir / f"eoffice_styled_{stamp}.xlsx"

    sheets: list[tuple[str, str]] = []

    # --- TOTAL sheet ---
    total_hdrs = ["Kod", "Ad", "Şablon", "Yeni borc", "Köhnə borc", "Cəmi"]
    total_num = {3, 4, 5}
    total_data: list[list[object]] = []
    for row in con.execute(
        "SELECT p.code, p.name, p.template_key, tb.new_debt, tb.old_debt, tb.total"
        " FROM parties p LEFT JOIN total_balances tb ON tb.party_id=p.id ORDER BY p.code"
    ):
        total_data.append([row["code"], row["name"], row["template_key"],
                           row["new_debt"], row["old_debt"], row["total"]])
    sheets.append(("TOTAL", _sheet_xml_styled(total_hdrs, total_data, total_num)))

    # --- Gündəlik hesabat sheet ---
    daily_hdrs = ["Kod", "Ad", "Ofis borcu", "Rayon borcu", "Ödəniş", "Qalıq", "Qalıq tarixi"]
    daily_num = {2, 3, 4, 5}
    daily_data: list[list[object]] = []
    for row in con.execute(
        "SELECT p.code, p.name, d.office_debt, d.region_debt, d.payment, d.balance, d.balance_note"
        " FROM daily_reports d JOIN parties p ON p.id=d.party_id ORDER BY ABS(d.balance) DESC"
    ):
        daily_data.append([row["code"], row["name"], row["office_debt"], row["region_debt"],
                           row["payment"], row["balance"], row["balance_note"]])
    sheets.append(("Gündəlik hesabat", _sheet_xml_styled(daily_hdrs, daily_data, daily_num)))

    # --- Əməliyyatlar sheet ---
    entry_hdrs = ["Tarix", "Kod", "Ad", "Məhsul/Məzmun", "Giriş say", "Çıxış say",
                  "Qiymət", "Məbləğ giriş", "Məbləğ çıxış", "Ölçü", "S/N", "Qeyd"]
    entry_num = {4, 5, 6, 7, 8}
    where = "WHERE e.party_id=?" if party_id is not None else ""
    params: tuple[object, ...] = (party_id,) if party_id is not None else ()
    entry_data: list[list[object]] = []
    for row in con.execute(
        f"SELECT e.entry_date, p.code, p.name, e.description, e.quantity_in, e.quantity_out,"
        " e.price, e.amount_in, e.amount_out, e.measure, e.serial_no, e.note"
        " FROM ledger_entries e LEFT JOIN parties p ON p.id=e.party_id"
        f" {where} ORDER BY e.entry_date, e.id",
        params,
    ):
        entry_data.append([_display_date(row["entry_date"]), row["code"], row["name"],
                           row["description"], row["quantity_in"], row["quantity_out"],
                           row["price"], row["amount_in"], row["amount_out"],
                           row["measure"], row["serial_no"], row["note"]])
    sheets.append(("Əməliyyatlar", _sheet_xml_styled(entry_hdrs, entry_data, entry_num)))

    # --- Per-party sheet if requested ---
    if party_id is not None:
        party = con.execute("SELECT code, name, template_key FROM parties WHERE id=?", (party_id,)).fetchone()
        if party:
            label = f"{party['code']} {party['name']}"[:31]
            sheets.append((label, _sheet_xml_styled(
                entry_hdrs, entry_data, entry_num
            )))

    _write_workbook_zip(path, sheets, styled=True)
    return path


def save_template(dest_path: Path) -> Path:
    """Copy the Ofislər.xlsx template (with formulas) to dest_path."""
    src = resource_path("Ofislər.xlsx")
    if not src.exists():
        raise FileNotFoundError(f"Şablon faylı tapılmadı: {src}")
    shutil.copy2(src, dest_path)
    return dest_path
