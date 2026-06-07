from __future__ import annotations

import html
import shutil
import zipfile
from datetime import date, datetime
from pathlib import Path

from .paths import project_root, resource_path, runtime_subdir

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


def _excel_serial(value: date) -> int:
    return (value - date(1899, 12, 30)).days


def _coerce_number(value) -> float:
    if value in (None, "", "—"):
        return 0.0
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return float(value)
    text = str(value).strip().replace(" ", "")
    if not text:
        return 0.0
    if "," in text and "." in text:
        if text.rfind(",") > text.rfind("."):
            text = text.replace(".", "").replace(",", ".")
        else:
            text = text.replace(",", "")
    else:
        text = text.replace(",", ".")
    try:
        return float(text)
    except ValueError:
        return 0.0


def _calc_col_widths(headers: list[str], rows: list[list[object]], number_cols: set[int]) -> list[float]:
    """Return optimal column widths (in Excel character units) for each column."""
    n = len(headers)
    widths = [float(len(str(h)) + 3) for h in headers]
    for row in rows[:800]:
        for c, val in enumerate(row[:n]):
            if val is None:
                continue
            length = len(str(val))
            if length + 3 > widths[c]:
                widths[c] = float(length + 3)
    result = []
    for c, w in enumerate(widths):
        if c in number_cols:
            # Wider numeric columns prevent overflow for values like 110,510.03 or negatives.
            w = max(w, 16.0)
        result.append(min(max(w * 1.12, 8.0), 72.0))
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


def _overall_rows_for_daily_template(headers: list[str], rows: list[list[object]]) -> list[dict[str, object]]:
    normalized = {str(h).strip().lower(): idx for idx, h in enumerate(headers)}

    def idx(*names: str) -> int | None:
        for name in names:
            found = normalized.get(name.lower())
            if found is not None:
                return found
        return None

    code_idx = idx("Kod")
    name_idx = idx("Ad", "Müştərinin adı")
    office_idx = idx("Ofis borcu", "Ofis/Borcu", "Borcu")
    region_idx = idx("Region borcu", "Rayon borcu", "Rayon/Borcu")
    payment_idx = idx("Ödəniş")
    note_idx = idx("Borc etiketi", "Qalıq tarixi", "Qeyd")
    last_debt_idx = idx("Son borc")

    result: list[dict[str, object]] = []
    for row in rows:
        def get(i: int | None) -> object:
            return row[i] if i is not None and i < len(row) else ""

        code = str(get(code_idx) or "").strip()
        name = str(get(name_idx) or "").strip()
        if not code and not name:
            continue
        office = _coerce_number(get(office_idx))
        region = _coerce_number(get(region_idx))
        payment = _coerce_number(get(payment_idx))
        note = str(get(note_idx) or "").strip()
        if not note:
            note = _display_date(get(last_debt_idx))
        result.append(
            {
                "code": code,
                "name": name,
                "office_debt": office,
                "region_debt": region,
                "payment": payment,
                "balance": office + region - payment,
                "note": note,
            }
        )
    return result


def _report_cell(ref: str, style: int, value: object = None, formula: str | None = None) -> str:
    if formula is not None:
        cached = "" if value in (None, "") else f"<v>{_coerce_number(value):.10g}</v>"
        return f'<c r="{ref}" s="{style}"><f>{html.escape(formula)}</f>{cached}</c>'
    if value in (None, ""):
        return f'<c r="{ref}" s="{style}"/>'
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return f'<c r="{ref}" s="{style}"><v>{float(value):.10g}</v></c>'
    text = html.escape(str(value))
    return f'<c r="{ref}" s="{style}" t="inlineStr"><is><t>{text}</t></is></c>'


def _daily_report_template_sheet_xml(data_rows: list[dict[str, object]]) -> str:
    last_row = max(4, len(data_rows) + 3)
    today_serial = _excel_serial(datetime.now().date())

    cols_xml = (
        '<cols>'
        '<col min="1" max="2" width="7.5546875" style="1" customWidth="1"/>'
        '<col min="3" max="3" width="38.88671875" style="1" customWidth="1"/>'
        '<col min="4" max="4" width="23" style="1" customWidth="1"/>'
        '<col min="5" max="5" width="25.109375" style="1" customWidth="1"/>'
        '<col min="6" max="6" width="19.109375" style="1" customWidth="1"/>'
        '<col min="7" max="7" width="20" style="1" customWidth="1"/>'
        '<col min="8" max="8" width="43.109375" style="1" customWidth="1"/>'
        '<col min="9" max="9" width="19.109375" style="1" customWidth="1"/>'
        '<col min="10" max="16384" width="9.109375" style="1"/>'
        '</cols>'
    )

    sheet_rows: list[str] = []
    sheet_rows.append(
        '<row r="1" spans="1:8" ht="26.25" customHeight="1">'
        f'{_report_cell("A1", 63, "Günlük hesabat")}'
        f'{_report_cell("B1", 64)}{_report_cell("C1", 64)}{_report_cell("D1", 64)}'
        f'{_report_cell("E1", 64)}{_report_cell("F1", 64)}{_report_cell("G1", 64)}'
        f'{_report_cell("H1", 65)}'
        '</row>'
    )
    sheet_rows.append(
        '<row r="2" spans="1:8" ht="26.25" customHeight="1">'
        f'{_report_cell("A2", 22)}{_report_cell("B2", 22)}{_report_cell("C2", 22)}'
        f'{_report_cell("D2", 23)}{_report_cell("E2", 54, today_serial)}'
        f'{_report_cell("F2", 29)}{_report_cell("H2", 22)}'
        '</row>'
    )
    headers = ["№", "Kod", "Müştərinin adı", "Ofis/Borcu", "Rayon/Borcu", "Ödəniş", "Qalıq", "Qalıq tarixi"]
    header_cells = "".join(_report_cell(_cell_ref(c, 3), 24, h) for c, h in enumerate(headers, 1))
    sheet_rows.append(f'<row r="3" spans="1:8" ht="26.25" customHeight="1">{header_cells}</row>')

    for offset, item in enumerate(data_rows, 1):
        r = offset + 3
        balance_formula = f"D{r}+E{r}-F{r}"
        cells = [
            _report_cell(f"A{r}", 25, offset),
            _report_cell(f"B{r}", 32, item["code"]),
            _report_cell(f"C{r}", 26, item["name"]),
            _report_cell(f"D{r}", 27, item["office_debt"]),
            _report_cell(f"E{r}", 27, item["region_debt"]),
            _report_cell(f"F{r}", 26, item["payment"] if abs(float(item["payment"] or 0)) > 0.0001 else ""),
            _report_cell(f"G{r}", 53, item["balance"], formula=balance_formula),
            _report_cell(f"H{r}", 39, item["note"]),
        ]
        sheet_rows.append(f'<row r="{r}" spans="1:8" ht="26.25" customHeight="1">{"".join(cells)}</row>')

    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        'xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
        'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" '
        'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
        'xmlns:x14ac="http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac" '
        'mc:Ignorable="x14ac">'
        f'<dimension ref="A1:H{last_row}"/>'
        '<sheetViews><sheetView tabSelected="1" topLeftCell="A6" zoomScale="96" zoomScaleNormal="96" '
        'zoomScaleSheetLayoutView="106" workbookViewId="0"><selection activeCell="B8" sqref="B8"/>'
        '</sheetView></sheetViews>'
        '<sheetFormatPr defaultColWidth="9.109375" defaultRowHeight="26.25" customHeight="1" x14ac:dyDescent="0.35"/>'
        f'{cols_xml}'
        f'<sheetData>{"".join(sheet_rows)}</sheetData>'
        '<mergeCells count="1"><mergeCell ref="A1:H1"/></mergeCells>'
        f'<autoFilter ref="A3:H{last_row}"/>'
        '<printOptions horizontalCentered="1"/>'
        '<pageMargins left="0" right="0" top="0" bottom="0" header="0" footer="0"/>'
        '<pageSetup paperSize="9" scale="57" orientation="portrait" horizontalDpi="360" verticalDpi="360"/>'
        '</worksheet>'
    )


def _write_daily_report_template_workbook(path: Path, sheet_xml: str) -> None:
    template_path = project_root() / "examples" / "GÜNLÜK HESABAT.xlsx"
    styles_xml = _STYLES_XML
    theme_xml = ""
    if template_path.exists():
        with zipfile.ZipFile(template_path) as src:
            styles_xml = src.read("xl/styles.xml").decode("utf-8")
            if "xl/theme/theme1.xml" in src.namelist():
                theme_xml = src.read("xl/theme/theme1.xml").decode("utf-8")

    theme_override = (
        '<Override PartName="/xl/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>'
        if theme_xml else ""
    )
    theme_rel = (
        '<Relationship Id="rIdTheme" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>'
        if theme_xml else ""
    )

    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr(
            "[Content_Types].xml",
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
            '<Default Extension="xml" ContentType="application/xml"/>'
            '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
            '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
            '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
            f'{theme_override}</Types>',
        )
        zf.writestr(
            "_rels/.rels",
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
            '</Relationships>',
        )
        zf.writestr(
            "xl/workbook.xml",
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
            '<bookViews><workbookView xWindow="0" yWindow="0" windowWidth="25590" windowHeight="12390"/></bookViews>'
            '<sheets><sheet name="Günlük hesabat əsas" sheetId="1" r:id="rId1"/></sheets>'
            '<calcPr calcId="191029" fullCalcOnLoad="1" forceFullCalc="1"/>'
            '</workbook>',
        )
        zf.writestr(
            "xl/_rels/workbook.xml.rels",
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
            '<Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
            f'{theme_rel}</Relationships>',
        )
        zf.writestr("xl/styles.xml", styles_xml)
        if theme_xml:
            zf.writestr("xl/theme/theme1.xml", theme_xml)
        zf.writestr("xl/worksheets/sheet1.xml", sheet_xml)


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

    header_set = {str(header).strip().lower() for header in headers}
    is_overall_report = (
        {"kod", "ad", "ofis borcu", "region borcu", "ödəniş"}.issubset(header_set)
        or {"kod", "ad", "ofis borcu", "rayon borcu", "ödəniş"}.issubset(header_set)
    )
    if is_overall_report:
        template_rows = _overall_rows_for_daily_template(headers, rows)
        sheet_xml = _daily_report_template_sheet_xml(template_rows)
        _write_daily_report_template_workbook(path, sheet_xml)
        return path

    # Detect numeric columns from a sample of rows (not only first row).
    number_cols: set[int] = set()
    sample = rows[:500]
    col_count = len(headers)
    for c in range(col_count):
        seen = 0
        numeric = 0
        for row in sample:
            if c >= len(row):
                continue
            val = row[c]
            if val in (None, "", "—"):
                continue
            seen += 1
            if isinstance(val, (int, float)) and not isinstance(val, bool):
                numeric += 1
                continue
            if isinstance(val, str):
                text = val.strip().replace(" ", "")
                if not text:
                    continue
                # Support both 12,345.67 and 12.345,67 formats
                if "," in text and "." in text:
                    if text.rfind(",") > text.rfind("."):
                        text = text.replace(".", "").replace(",", ".")
                    else:
                        text = text.replace(",", "")
                else:
                    text = text.replace(",", ".")
                try:
                    float(text)
                    numeric += 1
                except ValueError:
                    pass
        if seen and (numeric / seen) >= 0.8:
            number_cols.add(c)

    sheet_xml = _sheet_xml_styled(headers, rows, number_cols)
    _write_workbook_zip(path, [(label, sheet_xml)], styled=True)
    return path


def export_workbook(con, output_dir: Path | None = None, party_id: int | None = None, company_id: int | None = None) -> Path:
    """Plain (unstyled) full-workbook export — kept for backward compatibility."""
    output_dir = output_dir or runtime_subdir("exports")
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    path = output_dir / f"eoffice_export_{stamp}.xlsx"

    raw_sheets: list[tuple[str, list[list[object]]]] = []

    total_rows: list[list[object]] = [["Kod", "Ad", "Şablon", "Yeni borc", "Köhnə borc", "Cəmi"]]
    for row in con.execute(
        "SELECT p.code, p.name, p.template_key, tb.new_debt, tb.old_debt, tb.total"
        " FROM parties p LEFT JOIN total_balances tb ON tb.party_id=p.id AND tb.company_id=p.company_id"
        + (" WHERE p.company_id=?" if company_id is not None else "")
        + " ORDER BY p.code",
        (() if company_id is None else (company_id,)),
    ):
        total_rows.append([row["code"], row["name"], row["template_key"], row["new_debt"], row["old_debt"], row["total"]])
    raw_sheets.append(("TOTAL", total_rows))

    daily_rows: list[list[object]] = [["Kod", "Ad", "Ofis/Borcu", "Rayon/Borcu", "Ödəniş", "Qalıq", "Qalıq tarixi"]]
    for row in con.execute(
        "SELECT p.code, p.name, d.office_debt, d.region_debt, d.payment, d.balance, d.balance_note"
        " FROM daily_reports d JOIN parties p ON p.id=d.party_id AND p.company_id=d.company_id"
        + (" WHERE p.company_id=?" if company_id is not None else "")
        + " ORDER BY ABS(d.balance) DESC",
        (() if company_id is None else (company_id,)),
    ):
        daily_rows.append(
            [row["code"], row["name"], row["office_debt"], row["region_debt"], row["payment"], row["balance"], row["balance_note"]]
        )
    raw_sheets.append(("Gündəlik hesabat", daily_rows))

    filters = []
    params_list: list[object] = []
    if party_id is not None:
        filters.append("e.party_id=?")
        params_list.append(party_id)
    if company_id is not None:
        filters.append("e.company_id=?")
        params_list.append(company_id)
    where = "WHERE " + " AND ".join(filters) if filters else ""
    params: tuple[object, ...] = tuple(params_list)
    entry_rows: list[list[object]] = [
        ["Tarix", "Kod", "Ad", "Məhsul", "Giriş", "Çıxış", "Qiymət", "Məbləğ giriş", "Məbləğ çıxış", "Ölçü", "S/N", "Qeyd"]
    ]
    for row in con.execute(
        f"SELECT e.entry_date, p.code, p.name, e.description, e.quantity_in, e.quantity_out, e.price,"
        " e.amount_in, e.amount_out, e.measure, e.serial_no, e.note"
        " FROM ledger_entries e LEFT JOIN parties p ON p.id=e.party_id AND p.company_id=e.company_id"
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


def export_styled_workbook(con, output_dir: Path | None = None, party_id: int | None = None, company_id: int | None = None) -> Path:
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
        " FROM parties p LEFT JOIN total_balances tb ON tb.party_id=p.id AND tb.company_id=p.company_id"
        + (" WHERE p.company_id=?" if company_id is not None else "")
        + " ORDER BY p.code",
        (() if company_id is None else (company_id,)),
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
        " FROM daily_reports d JOIN parties p ON p.id=d.party_id AND p.company_id=d.company_id"
        + (" WHERE p.company_id=?" if company_id is not None else "")
        + " ORDER BY ABS(d.balance) DESC",
        (() if company_id is None else (company_id,)),
    ):
        daily_data.append([row["code"], row["name"], row["office_debt"], row["region_debt"],
                           row["payment"], row["balance"], row["balance_note"]])
    sheets.append(("Gündəlik hesabat", _sheet_xml_styled(daily_hdrs, daily_data, daily_num)))

    # --- Əməliyyatlar sheet ---
    entry_hdrs = ["Tarix", "Kod", "Ad", "Məhsul/Məzmun", "Giriş say", "Çıxış say",
                  "Qiymət", "Məbləğ giriş", "Məbləğ çıxış", "Ölçü", "S/N", "Qeyd"]
    entry_num = {4, 5, 6, 7, 8}
    filters = []
    params_list = []
    if party_id is not None:
        filters.append("e.party_id=?")
        params_list.append(party_id)
    if company_id is not None:
        filters.append("e.company_id=?")
        params_list.append(company_id)
    where = "WHERE " + " AND ".join(filters) if filters else ""
    params: tuple[object, ...] = tuple(params_list)
    entry_data: list[list[object]] = []
    for row in con.execute(
        f"SELECT e.entry_date, p.code, p.name, e.description, e.quantity_in, e.quantity_out,"
        " e.price, e.amount_in, e.amount_out, e.measure, e.serial_no, e.note"
        " FROM ledger_entries e LEFT JOIN parties p ON p.id=e.party_id AND p.company_id=e.company_id"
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
