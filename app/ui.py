from __future__ import annotations

import re
import sqlite3
import sys
from datetime import date, datetime
from html import escape
from pathlib import Path

from PySide6.QtCore import (
    QEasingCurve,
    QEvent,
    QObject,
    QPoint,
    QPropertyAnimation,
    QMarginsF,
    QSettings,
    Qt,
    QThread,
    QTimer,
    QVariantAnimation,
    Signal,
)
from PySide6.QtGui import QBrush, QColor, QPainter, QPen, QShortcut, QTextDocument, QKeySequence, QPageLayout
from PySide6.QtPrintSupport import QPrintDialog, QPrinter
from PySide6.QtWidgets import (
    QApplication,
    QAbstractItemView,
    QAbstractScrollArea,
    QCompleter,
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QFileDialog,
    QFormLayout,
    QFrame,
    QGraphicsOpacityEffect,
    QGraphicsDropShadowEffect,
    QGridLayout,
    QHBoxLayout,
    QHeaderView,
    QInputDialog,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMenu,
    QMessageBox,
    QPushButton,
    QSplitter,
    QSizePolicy,
    QStackedWidget,
    QStyledItemDelegate,
    QTableWidget,
    QTextEdit,
    QTableWidgetItem,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from .database import (
    DB_PATH,
    NEW_PARTY_TEMPLATE_KEYS,
    OFFICE_COMPANY_ID,
    REGION_COMPANY_ID,
    TEMPLATES,
    add_audit_log,
    backup_db,
    chart_series,
    clear_all_data,
    connect,
    create_empty_ledger_entry,
    create_party,
    daily_reports_for_party,
    dashboard_stats,
    debt_entries_for_party_date,
    debt_increase_rows,
    delete_ledger_entries,
    delete_parties,
    delete_products,
    ensure_daily_backup,
    init_db,
    ledger_for_party,
    list_backups,
    list_companies,
    normalize_template_key,
    party_detail,
    party_notes,
    period_stats,
    recompute_balances,
    report_rows,
    overall_report_rows,
    restore_db_from_backup,
    search_parties,
    search_products,
    template_breakdown,
    top_debtors,
    product_usage_rows,
    update_daily_report_cell,
    update_ledger_cell,
    update_party_cell,
    update_product_cell,
    upsert_product,
)
from .excel_exporter import export_report_table, export_styled_workbook, export_workbook, save_template
from .excel_importer import import_workbook
from .paths import resource_path, runtime_subdir


PERIODS = {"Günlük": "daily", "Həftəlik": "weekly", "Aylıq": "monthly", "İllik": "yearly"}
OVERALL_REPORT_KEY = "overall"
WORKSPACE_WINDOWS: dict[int, "MainWindow"] = {}
EDIT_COLUMNS = {
    1: "entry_date",
    2: "description",
    3: "width",
    4: "length",
    5: "quantity_in",
    6: "quantity_out",
    7: "area",
    8: "price",
    9: "amount_in",
    10: "amount_out",
    11: "measure",
    12: "serial_no",
    13: "note",
}
PARTY_EDIT_COLUMNS = {1: "code", 3: "name", 4: "template_key", 6: "old_debt"}
PRODUCT_EDIT_COLUMNS = {1: "name", 2: "category", 3: "unit", 4: "quantity", 5: "last_price", 8: "note"}
DAILY_REPORT_EDIT_COLUMNS = {2: "region_debt", 3: "payment", 5: "balance_note"}
TEMPLATE_COLORS = {
    "purchase": "#047857",
    "purchase_serial": "#0f766e",
    "sale": "#0369a1",
    "mixed": "#6d28d9",
    "afiq_sale": "#0f766e",
}
SETTINGS = QSettings("EOffice", "EOfficeDesktop")


THEME = """
QMainWindow, QWidget {
    background: #f4f7fb;
    color: #172033;
    font-family: Inter, Segoe UI, Arial;
    font-size: 13px;
}
QFrame#Sidebar {
    background: #ffffff;
    border-right: 1px solid #d9e3ee;
}
QPushButton {
    background: #eef4fb;
    border: 1px solid #d2deea;
    color: #172033;
    padding: 10px 13px;
    border-radius: 7px;
    text-align: left;
}
QPushButton:hover {
    background: #e0f2fe;
    border-color: #38bdf8;
}
QPushButton:pressed {
    background: #c7e8fb;
}
QPushButton:disabled {
    background: #e5e7eb;
    border-color: #cbd5e1;
    color: #94a3b8;
}
QPushButton#Primary {
    background: #2563eb;
    border-color: #2563eb;
    color: #ffffff;
    font-weight: 700;
}
QPushButton#Accent {
    background: #0f766e;
    border-color: #0f766e;
    color: #ffffff;
    font-weight: 700;
}
QPushButton#Warn {
    background: #f59e0b;
    border-color: #d97706;
    color: #ffffff;
}
QPushButton#TableAction {
    background: #0f766e;
    border-color: #0f766e;
    color: #ffffff;
    padding: 6px 10px;
    border-radius: 6px;
    text-align: center;
    font-weight: 700;
}
QPushButton[active="true"] {
    background: #2563eb;
    border-color: #2563eb;
    color: #ffffff;
    font-weight: 700;
}
QLineEdit, QComboBox {
    background: #ffffff;
    border: 1px solid #cbd5e1;
    border-radius: 7px;
    padding: 9px;
    color: #172033;
    selection-background-color: #bfdbfe;
    selection-color: #111827;
}
QTabWidget::pane {
    border: 1px solid #d9e3ee;
    border-radius: 8px;
}
QTabBar::tab {
    background: #e8eef6;
    color: #334155;
    padding: 9px 16px;
    border-top-left-radius: 7px;
    border-top-right-radius: 7px;
}
QTabBar::tab:selected {
    background: #2563eb;
    color: white;
}
QTableWidget {
    background: #ffffff;
    alternate-background-color: #f1f5f9;
    gridline-color: #dbe4ef;
    border: 1px solid #d9e3ee;
    border-radius: 8px;
    selection-background-color: #bfdbfe;
    selection-color: #0b1220;
}
QTableWidget::item {
    padding: 5px;
}
QTableWidget::item:selected {
    background: #bfdbfe;
    color: #0b1220;
}
QHeaderView::section {
    font-weight: 700;
}
QTableWidget QLineEdit {
    background: #ffffff;
    color: #111827;
    border: 2px solid #2563eb;
    border-radius: 6px;
    padding: 5px;
    selection-background-color: #bfdbfe;
    selection-color: #111827;
}
QHeaderView::section, QTableCornerButton::section {
    background: #eef4fb;
    color: #334155;
    padding: 9px;
    border: none;
    border-right: 1px solid #d9e3ee;
    border-bottom: 1px solid #d9e3ee;
    font-weight: 700;
}
QHeaderView::section:hover {
    background: #e0f2fe;
}
QTableWidget::item {
    padding: 8px;
}
QTableWidget::item:selected {
    background: #dbeafe;
    color: #111827;
}
QLabel#Title {
    font-size: 25px;
    font-weight: 800;
    color: #0f172a;
}
QLabel#Section {
    font-size: 17px;
    font-weight: 700;
    color: #0f172a;
}
QLabel#Muted {
    color: #475569;
}
QFrame#Card {
    background: #ffffff;
    border: 1px solid #d9e3ee;
    border-radius: 8px;
}
QFrame#GlowCard {
    background: #ffffff;
    border: 1px solid #d9e3ee;
    border-radius: 8px;
}
QFrame#MetricCard {
    background: qlineargradient(x1:0, y1:0, x2:0, y2:1, stop:0 #ffffff, stop:1 #f8fbff);
    border: 1px solid #cfdced;
    border-radius: 12px;
}
QFrame#MetricCard:hover {
    background: #ffffff;
    border: 1px solid #7cb3ff;
}
QFrame#AccentStrip {
    border: none;
    border-radius: 2px;
}
QFrame#DashboardPanel {
    background: qlineargradient(x1:0, y1:0, x2:0, y2:1, stop:0 #ffffff, stop:1 #f7fbff);
    border: 1px solid #d4e3f2;
    border-radius: 12px;
}
QFrame#DashboardPanel:hover {
    border: 1px solid #7cb3ff;
}
QLabel#MetricTitle {
    color: #475569;
    font-size: 12px;
    font-weight: 700;
}
QLabel#MetricValue {
    font-size: 26px;
    font-weight: 900;
}
QLabel#CardValue {
    font-size: 24px;
    font-weight: 800;
    color: #0f172a;
}
QLabel#Badge {
    border-radius: 6px;
    padding: 4px 8px;
    font-weight: 700;
}
QFrame#BusyOverlay {
    background: rgba(15, 23, 42, 120);
}
QLabel#BusyText {
    background: #ffffff;
    color: #0f172a;
    border: 1px solid #d9e3ee;
    border-radius: 8px;
    padding: 14px 20px;
    font-weight: 800;
}
QLabel#Toast {
    background: rgba(15, 23, 42, 225);
    color: #f8fafc;
    border: 1px solid #334155;
    border-radius: 9px;
    padding: 9px 12px;
    font-weight: 700;
}
QLabel#Toast[tone="success"] {
    background: rgba(6, 78, 59, 235);
    border-color: #10b981;
}
QLabel#Toast[tone="warn"] {
    background: rgba(120, 53, 15, 235);
    border-color: #f59e0b;
}
QLabel#Toast[tone="error"] {
    background: rgba(127, 29, 29, 235);
    border-color: #ef4444;
}
"""


class ImportWorker(QThread):
    finished_ok = Signal(str)
    failed = Signal(str)

    def __init__(self, xlsx_path: Path | None = None, company_id: int = OFFICE_COMPANY_ID):
        super().__init__()
        self.xlsx_path = xlsx_path
        self.company_id = company_id

    def run(self) -> None:
        con = None
        xlsx = self.xlsx_path or resource_path("Ofislər.xlsx")
        try:
            con = connect()
            init_db(con)
            if xlsx.exists():
                backup_db(label="before_import")
                result = import_workbook(con, xlsx, company_id=self.company_id)
                self.finished_ok.emit(result.message)
            else:
                self.finished_ok.emit("Ofislər.xlsx tapılmadı, boş baza açıldı.")
        except Exception as exc:
            try:
                if con is None:
                    con = connect()
                    init_db(con)
                con.execute(
                    "INSERT INTO import_batches(file_name, imported_at, status, rows_imported, error) VALUES (?, ?, ?, 0, ?)",
                    (xlsx.name, datetime.now().isoformat(timespec="seconds"), "failed", str(exc)),
                )
                con.commit()
            except Exception:
                pass
            self.failed.emit(str(exc))
        finally:
            if con is not None:
                con.close()


class ExportWorker(QThread):
    finished_ok = Signal(str, str)
    failed = Signal(str)

    def __init__(
        self,
        kind: str,
        dest: Path | None = None,
        party_id: int | None = None,
        company_id: int | None = None,
        headers: list[str] | None = None,
        rows: list[list[str]] | None = None,
        label: str = "Hesabat",
    ):
        super().__init__()
        self.kind = kind
        self.dest = dest
        self.party_id = party_id
        self.company_id = company_id
        self.headers = headers or []
        self.rows = rows or []
        self.label = label

    def run(self) -> None:
        con = None
        try:
            if self.kind == "report":
                path = export_report_table(self.headers, self.rows, self.label)
            else:
                con = connect()
                init_db(con)
                if self.kind == "styled":
                    output_dir = self.dest.parent if self.dest else None
                    path = export_styled_workbook(con, output_dir=output_dir, party_id=self.party_id, company_id=self.company_id)
                else:
                    path = export_workbook(con, party_id=self.party_id, company_id=self.company_id)
            if self.dest:
                import shutil as _shutil
                _shutil.move(str(path), self.dest)
                path = self.dest
            self.finished_ok.emit(str(path), self.kind)
        except Exception as exc:
            self.failed.emit(str(exc))
        finally:
            if con is not None:
                con.close()


class SheetTable(QTableWidget):
    def _fill_today_if_empty_date(self) -> bool:
        item = self.currentItem()
        if not item or item.text().strip():
            return False
        header = self.horizontalHeaderItem(item.column())
        if not header or header.text() != "Tarix":
            return False
        item.setText(format_date(date.today().isoformat()))
        return True

    def keyPressEvent(self, event):
        if event.modifiers() & Qt.ControlModifier and event.key() == Qt.Key_D:
            for item in self.selectedItems() or [self.currentItem()]:
                if not item or item.row() <= 0:
                    continue
                above = self.item(item.row() - 1, item.column())
                if above:
                    item.setText(above.text())
            return
        if event.key() in (Qt.Key_Return, Qt.Key_Enter):
            self._fill_today_if_empty_date()
            item = self.currentItem()
            if item and item.flags() & Qt.ItemIsEditable:
                self.editItem(item)
            return
        if event.key() == Qt.Key_F2:
            item = self.currentItem()
            if item and item.flags() & Qt.ItemIsEditable:
                self.editItem(item)
            return
        if event.key() in (Qt.Key_Delete, Qt.Key_Backspace):
            if self.selectionModel().selectedRows() and hasattr(self, "_delete_row_callback"):
                self._delete_row_callback()
                return
            for item in self.selectedItems():
                if item and (item.flags() & Qt.ItemIsEditable):
                    item.setText("")
            return
        super().keyPressEvent(event)


class NavigatingLineEdit(QLineEdit):
    def __init__(self, table: QTableWidget, parent=None):
        super().__init__(parent)
        self.table = table
        self._original_text = ""

    def showEvent(self, event):
        super().showEvent(event)
        self._original_text = self.text()

    def keyPressEvent(self, event):
        completer = self.completer()
        popup_visible = bool(completer and completer.popup() and completer.popup().isVisible())
        if popup_visible and event.key() in (Qt.Key_Up, Qt.Key_Down, Qt.Key_Return, Qt.Key_Enter):
            super().keyPressEvent(event)
            return
        if event.key() in (Qt.Key_Return, Qt.Key_Enter):
            item = self.table.currentItem()
            if item and item.flags() & Qt.ItemIsEditable:
                item.setText(self.text())
            row, col = self.table.currentRow(), self.table.currentColumn()
            self.table.setFocus()
            self.table.setCurrentCell(row, col)
            return
        if event.key() == Qt.Key_Tab and not (event.modifiers() & Qt.ShiftModifier):
            self._save_and_move(Qt.Key_Right)
            return
        if event.key() == Qt.Key_Tab and (event.modifiers() & Qt.ShiftModifier):
            self._save_and_move(Qt.Key_Left)
            return
        if event.key() == Qt.Key_Escape:
            item = self.table.currentItem()
            if item:
                item.setText(self._original_text)
            self.table.setFocus()
            return
        if event.key() == Qt.Key_Left:
            if self.cursorPosition() == 0 and not self.hasSelectedText():
                self._save_and_move(Qt.Key_Left)
            else:
                super().keyPressEvent(event)
            return
        if event.key() == Qt.Key_Right:
            if self.cursorPosition() == len(self.text()) and not self.hasSelectedText():
                self._save_and_move(Qt.Key_Right)
            else:
                super().keyPressEvent(event)
            return
        if event.key() in (Qt.Key_Up, Qt.Key_Down):
            self._save_and_move(event.key())
            return
        super().keyPressEvent(event)

    def _save_and_move(self, key: int) -> None:
        row = self.table.currentRow()
        col = self.table.currentColumn()
        item = self.table.currentItem()
        if item and item.flags() & Qt.ItemIsEditable:
            item.setText(self.text())
        if key == Qt.Key_Left:
            col = max(0, col - 1)
            while col > 0 and (self.table.isColumnHidden(col) or not (self.table.item(row, col) and self.table.item(row, col).flags() & Qt.ItemIsEditable)):
                col -= 1
        elif key == Qt.Key_Right:
            col = min(self.table.columnCount() - 1, col + 1)
            while col < self.table.columnCount() - 1 and (self.table.isColumnHidden(col) or not (self.table.item(row, col) and self.table.item(row, col).flags() & Qt.ItemIsEditable)):
                col += 1
        elif key == Qt.Key_Up:
            row = max(0, row - 1)
        elif key == Qt.Key_Down:
            row = min(self.table.rowCount() - 1, row + 1)
        self.table.setFocus()
        self.table.setCurrentCell(row, col)


class HeaderInsertController(QObject):
    def __init__(self, table: QTableWidget, parent=None):
        super().__init__(parent or table)
        self.table = table
        self.mode = ""
        self.section = -1
        self.button = QPushButton("+", table)
        self.button.setFixedSize(22, 22)
        self.button.setObjectName("Primary")
        self.button.hide()
        self.button.clicked.connect(self.open_menu)
        table.horizontalHeader().setMouseTracking(True)
        table.verticalHeader().setMouseTracking(True)
        table.horizontalHeader().installEventFilter(self)
        table.verticalHeader().installEventFilter(self)

    def eventFilter(self, watched, event):
        if event.type() == QEvent.MouseMove:
            if watched is self.table.horizontalHeader():
                section = watched.logicalIndexAt(event.position().toPoint())
                if section >= 0:
                    core_columns = int(self.table.property("core_columns") or 11)
                    if section < core_columns:
                        self.button.hide()
                        return super().eventFilter(watched, event)
                    self.mode = "column"
                    self.section = section
                    x = watched.sectionPosition(section) + watched.sectionSize(section) - 11
                    self.button.move(watched.mapTo(self.table, QPoint(x, 2)))
                    self.button.show()
            elif watched is self.table.verticalHeader():
                section = watched.logicalIndexAt(event.position().toPoint())
                if section >= 0:
                    self.mode = "row"
                    self.section = section
                    y = watched.sectionPosition(section) + watched.sectionSize(section) - 11
                    self.button.move(watched.mapTo(self.table, QPoint(2, y)))
                    self.button.show()
        elif event.type() == QEvent.Leave:
            self.button.hide()
        return super().eventFilter(watched, event)

    def open_menu(self) -> None:
        if self.section < 0:
            return
        menu = QMenu(self.table)
        if self.mode == "row":
            before = menu.addAction("Sətir yuxarı əlavə et")
            after = menu.addAction("Sətir aşağı əlavə et")
            action = menu.exec(self.button.mapToGlobal(QPoint(0, self.button.height())))
            if action == before:
                if hasattr(self.table, "_insert_row_callback"):
                    self.table._insert_row_callback(self.section)
                else:
                    insert_blank_ledger_row(self.table, self.section)
            elif action == after:
                if hasattr(self.table, "_insert_row_callback"):
                    self.table._insert_row_callback(self.section + 1)
                else:
                    insert_blank_ledger_row(self.table, self.section + 1)
        elif self.mode == "column":
            before = menu.addAction("Boş sütun əvvəl əlavə et")
            after = menu.addAction("Boş sütun sonra əlavə et")
            action = menu.exec(self.button.mapToGlobal(QPoint(0, self.button.height())))
            if action == before:
                insert_extra_column(self.table, self.section)
            elif action == after:
                insert_extra_column(self.table, self.section + 1)


class SpreadsheetDelegate(QStyledItemDelegate):
    def createEditor(self, parent, option, index):
        table = parent.parent()
        return NavigatingLineEdit(table, parent)


class ProductCompleterDelegate(SpreadsheetDelegate):
    def __init__(self, product_provider, parent=None):
        super().__init__(parent)
        self.product_provider = product_provider

    def createEditor(self, parent, option, index):
        table = parent.parent()
        editor = NavigatingLineEdit(table, parent)
        completer = QCompleter(self.product_provider(), editor)
        completer.setCaseSensitivity(Qt.CaseInsensitive)
        completer.setFilterMode(Qt.MatchContains)
        completer.setCompletionMode(QCompleter.PopupCompletion)
        completer.setMaxVisibleItems(14)
        popup = completer.popup()
        popup.setMinimumWidth(420)
        popup.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        editor.setCompleter(completer)
        return editor


class LineChart(QWidget):
    def __init__(self, title: str):
        super().__init__()
        self.title = title
        self.series: list[tuple[str, list[float], str]] = []
        self.labels: list[str] = []
        self._draw_progress = 1.0
        self._draw_anim: QVariantAnimation | None = None
        self.setMinimumHeight(360)

    def _start_draw_animation(self) -> None:
        if self._draw_anim:
            self._draw_anim.stop()
        anim = QVariantAnimation(self)
        anim.setDuration(380)
        anim.setEasingCurve(QEasingCurve.OutCubic)
        anim.setStartValue(0.0)
        anim.setEndValue(1.0)

        def _tick(v):
            self._draw_progress = float(v)
            self.update()

        anim.valueChanged.connect(_tick)
        anim.finished.connect(lambda: setattr(self, "_draw_progress", 1.0))
        anim.start()
        self._draw_anim = anim

    def set_values(self, values: list[float], labels: list[str] | None = None) -> None:
        self.series = [("", values, "#0f766e")]
        self.labels = labels or []
        self._start_draw_animation()

    def set_series(self, series: list[tuple[str, list[float], str]], labels: list[str] | None = None) -> None:
        self.series = series
        self.labels = labels or []
        self._start_draw_animation()

    def paintEvent(self, event):
        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing)
        fm = painter.fontMetrics()
        bounds = self.rect().adjusted(2, 2, -2, -2)
        painter.setPen(QPen(QColor("#cdd9e8"), 1))
        painter.setBrush(QColor("#ffffff"))
        painter.drawRoundedRect(bounds, 8, 8)

        title_font = painter.font()
        title_font.setBold(True)
        current_pt = title_font.pointSize()
        if current_pt <= 0:
            current_pt = max(9, QApplication.font().pointSize())
        title_font.setPointSize(current_pt + 1)
        painter.setFont(title_font)
        painter.setPen(QPen(QColor("#0f172a"), 1))
        painter.drawText(18, 28, self.title)
        painter.setFont(QApplication.font())

        legend_items = [(lbl, clr) for lbl, _, clr in self.series if lbl]
        lx = bounds.right() - 18
        for lbl, clr in reversed(legend_items):
            w = fm.horizontalAdvance(lbl)
            lx -= w
            painter.setPen(QPen(QColor("#334155"), 1))
            painter.drawText(lx, 28, lbl)
            painter.setBrush(QColor(clr))
            painter.setPen(Qt.NoPen)
            painter.drawEllipse(lx - 15, 19, 9, 9)
            lx -= 24

        rect = bounds.adjusted(58, 54, -22, -42)
        all_values = [v for _, vals, _ in self.series for v in vals] or [0]
        if not any(abs(v) > 0 for v in all_values):
            painter.setPen(QPen(QColor("#64748b"), 1))
            painter.drawText(rect, Qt.AlignCenter, "Qrafik üçün məlumat yoxdur")
            return
        min_val = min(0.0, min(all_values))
        max_val = max(all_values)
        if max_val == min_val:
            max_val = min_val + 1
        span = max_val - min_val
        min_val -= span * 0.08
        max_val += span * 0.08
        span = max_val - min_val

        grid_pen = QPen(QColor("#e2e8f0"), 1)
        label_pen = QPen(QColor("#64748b"), 1)
        for i in range(5):
            ratio = i / 4
            y = rect.top() + ratio * rect.height()
            value = max_val - ratio * span
            painter.setPen(grid_pen)
            painter.drawLine(rect.left(), y, rect.right(), y)
            painter.setPen(label_pen)
            painter.drawText(8, int(y + 4), f"{value:,.0f}")
        if min_val < 0 < max_val:
            zero_y = rect.bottom() - ((0 - min_val) / span) * rect.height()
            painter.setPen(QPen(QColor("#94a3b8"), 1))
            painter.drawLine(rect.left(), zero_y, rect.right(), zero_y)

        n_points = max((len(vals) for _, vals, _ in self.series), default=1)
        step = rect.width() / max(1, n_points - 1)
        painter.setPen(QPen(QColor("#cbd5e1"), 1))
        painter.drawLine(rect.left(), rect.bottom(), rect.right(), rect.bottom())
        painter.drawLine(rect.left(), rect.top(), rect.left(), rect.bottom())

        for _s_idx, (_label, values, color) in enumerate(self.series):
            graph_points = []
            for idx, value in enumerate(values):
                x = rect.left() + idx * step
                y = rect.bottom() - ((value - min_val) / span) * rect.height()
                graph_points.append((x, y))
            visible_count = max(1, int(len(graph_points) * self._draw_progress))
            visible_points = graph_points[:visible_count]
            painter.setPen(QPen(QColor(color), 3))
            for a, b in zip(visible_points, visible_points[1:]):
                painter.drawLine(a[0], a[1], b[0], b[1])
            painter.setBrush(QColor("#ffffff"))
            painter.setPen(QPen(QColor(color), 3))
            for x, y in visible_points:
                painter.drawEllipse(x - 4, y - 4, 8, 8)
        if self.labels:
            painter.setPen(QPen(QColor("#334155"), 1))
            painter.drawText(rect.left(), rect.bottom() + 24, self.labels[0])
            last_w = fm.horizontalAdvance(self.labels[-1])
            painter.drawText(rect.right() - last_w, rect.bottom() + 24, self.labels[-1])


class StatCard(QFrame):
    def __init__(self, title: str, accent: str = "#38e5c0"):
        super().__init__()
        self.accent = accent
        self._last_numeric_value = 0.0
        self._value_anim: QVariantAnimation | None = None
        self.setObjectName("MetricCard")
        self.setMinimumHeight(82)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(12, 10, 12, 10)
        layout.setSpacing(6)
        strip = QFrame()
        strip.setObjectName("AccentStrip")
        strip.setFixedHeight(4)
        strip.setStyleSheet(f"background: {accent};")
        label = QLabel(title)
        label.setObjectName("MetricTitle")
        self.value = QLabel("0")
        self.value.setObjectName("MetricValue")
        self.value.setStyleSheet(f"color: {accent};")
        self.value.setMinimumHeight(32)
        self.value.setTextInteractionFlags(Qt.TextSelectableByMouse)
        layout.addWidget(strip)
        layout.addWidget(label)
        layout.addWidget(self.value)

    def _parse_numeric_text(self, text: str) -> tuple[str, float, str] | None:
        m = re.search(r"(-?\d[\d,]*(?:\.\d+)?)", text)
        if not m:
            return None
        raw = m.group(1).replace(",", "")
        try:
            number = float(raw)
        except ValueError:
            return None
        return text[: m.start(1)], number, text[m.end(1) :]

    def _render_number(self, value: float, decimals: int = 0) -> str:
        if decimals > 0:
            return f"{value:,.{decimals}f}"
        return f"{value:,.0f}"

    def set_value(self, text: str, color: str | None = None) -> None:
        parsed = self._parse_numeric_text(text)
        self.value.setStyleSheet(f"color: {color or self.accent};")
        if not parsed:
            self.value.setText(text)
            return
        prefix, target_value, suffix = parsed
        decimals = 2 if "." in str(target_value) else 0
        if self._value_anim:
            self._value_anim.stop()
        anim = QVariantAnimation(self)
        anim.setDuration(340)
        anim.setEasingCurve(QEasingCurve.OutCubic)
        anim.setStartValue(self._last_numeric_value)
        anim.setEndValue(target_value)

        def _on_tick(v):
            current = float(v)
            self.value.setText(f"{prefix}{self._render_number(current, decimals)}{suffix}")

        anim.valueChanged.connect(_on_tick)
        anim.finished.connect(lambda: setattr(self, "_last_numeric_value", target_value))
        anim.start()
        self._value_anim = anim


class ColumnFilterDialog(QDialog):
    def __init__(self, parent: QTableWidget, section: int, kind: str, title: str):
        super().__init__(parent)
        self.table = parent
        self.section = section
        self.setWindowTitle(f"Filter - {title}")
        self.setMinimumWidth(460)
        self.cleared = False
        layout = QVBoxLayout(self)
        layout.setSpacing(10)
        self.kind = kind
        title_label = QLabel(title)
        title_label.setObjectName("Title")
        subtitle = QLabel(self._kind_hint(kind))
        subtitle.setObjectName("Muted")
        layout.addWidget(title_label)
        layout.addWidget(subtitle)

        form = QFormLayout()
        self.operator = QComboBox()
        if kind == "number":
            options = [
                ("Bərabərdir", "eq"),
                ("Böyükdür", "gt"),
                ("Kiçikdir", "lt"),
                ("Aralıq", "between"),
                ("Boşdur", "empty"),
                ("Boş deyil", "not_empty"),
            ]
        elif kind == "date":
            options = [
                ("Tarix bərabərdir", "eq"),
                ("Sonra", "gt"),
                ("Əvvəl", "lt"),
                ("Aralıq", "between"),
                ("Boşdur", "empty"),
                ("Boş deyil", "not_empty"),
            ]
        else:
            options = [
                ("Daxilində var", "contains"),
                ("Daxilində yoxdur", "not_contains"),
                ("Bərabərdir", "eq"),
                ("Başlayır", "starts"),
                ("Boşdur", "empty"),
                ("Boş deyil", "not_empty"),
            ]
        for label, key in options:
            self.operator.addItem(label, key)
        self.value = QLineEdit()
        self.value2 = QLineEdit()
        if kind == "date":
            self.value.setPlaceholderText("məs: 24.05.2026")
            self.value2.setPlaceholderText("aralığın sonu")
        elif kind == "number":
            self.value.setPlaceholderText("məs: 1000")
            self.value2.setPlaceholderText("aralığın sonu")
        else:
            self.value.setPlaceholderText("axtarış mətni")
            self.value2.setPlaceholderText("yalnız aralıq üçün")
        form.addRow("Necə axtarılsın", self.operator)
        form.addRow("Axtarılacaq dəyər", self.value)
        form.addRow("İkinci dəyər", self.value2)
        layout.addLayout(form)

        self.result_label = QLabel("")
        self.result_label.setObjectName("Muted")
        layout.addWidget(self.result_label)

        self.examples_label = QLabel(self._sample_text())
        self.examples_label.setObjectName("Muted")
        self.examples_label.setWordWrap(True)
        layout.addWidget(self.examples_label)

        buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        buttons.button(QDialogButtonBox.Ok).setText("Tətbiq et")
        buttons.button(QDialogButtonBox.Cancel).setText("Bağla")
        clear_btn = buttons.addButton("Filteri sil", QDialogButtonBox.ResetRole)
        clear_btn.clicked.connect(self.clear_filter)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)
        self.operator.currentIndexChanged.connect(self._update_state)
        self.value.textChanged.connect(self._update_state)
        self.value2.textChanged.connect(self._update_state)
        self._update_state()

    def _kind_hint(self, kind: str) -> str:
        if kind == "number":
            return "Rəqəm sütunu: məbləğ, say, qiymət və KVm üzrə filtr."
        if kind == "date":
            return "Tarix sütunu: gün, aralıq, əvvəl və sonra üzrə filtr."
        return "Mətn sütunu: məhsul, müştəri adı, kod və qeyd üzrə filtr."

    def _sample_text(self) -> str:
        samples: list[str] = []
        for row in range(self.table.rowCount()):
            item = self.table.item(row, self.section)
            text = item.text().strip() if item else ""
            if text and text not in samples:
                samples.append(text)
            if len(samples) >= 4:
                break
        return "Nümunələr: " + " | ".join(samples) if samples else "Bu sütunda hələ nümunə dəyər yoxdur."

    def _update_state(self) -> None:
        op = self.operator.currentData()
        needs_value = op not in {"empty", "not_empty"}
        needs_second = op == "between"
        self.value.setEnabled(needs_value)
        self.value2.setEnabled(needs_second)
        if not needs_second:
            self.value2.clear()
        candidate = self.filter_data()
        filters = dict(self.table.property("column_filters") or {})
        if candidate["op"] in {"empty", "not_empty"} or candidate["value"]:
            filters[self.section] = candidate
        else:
            filters.pop(self.section, None)
        visible = 0
        total = self.table.rowCount()
        for row in range(total):
            matched = True
            for section, rule in filters.items():
                item = self.table.item(row, int(section))
                text = item.text().strip() if item else ""
                if not filter_matches(text, rule):
                    matched = False
                    break
            visible += int(matched)
        self.result_label.setText(f"Nəticə: {visible} / {total} sətir görünəcək")

    def clear_filter(self) -> None:
        self.cleared = True
        self.accept()

    def filter_data(self) -> dict[str, str]:
        return {
            "kind": self.kind,
            "op": str(self.operator.currentData()),
            "value": self.value.text().strip(),
            "value2": self.value2.text().strip(),
        }


class NewPartyDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Yeni müştəri/ofis")
        self.setMinimumWidth(450)
        layout = QFormLayout(self)
        self.name = QLineEdit()
        self.code = QLineEdit()
        self.code.setPlaceholderText("Boş qalarsa avtomatik veriləcək")
        self.template = QComboBox()
        for key in NEW_PARTY_TEMPLATE_KEYS:
            template = TEMPLATES[key]
            self.template.addItem(template.name, key)
        self.old_debt = QLineEdit("0")
        self.note = QLineEdit()
        layout.addRow("Ad", self.name)
        layout.addRow("Kod", self.code)
        layout.addRow("Şablon", self.template)
        layout.addRow("Köhnə borc", self.old_debt)
        layout.addRow("Qeyd", self.note)
        buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

    def values(self):
        try:
            old_debt = float(self.old_debt.text().replace(",", ".") or 0)
        except ValueError:
            old_debt = 0.0
        return {
            "name": self.name.text().strip(),
            "code": self.code.text().strip() or None,
            "template_key": self.template.currentData(),
            "old_debt": old_debt,
            "note": self.note.text().strip() or None,
        }


class MainWindow(QMainWindow):
    def __init__(self, company_id: int = OFFICE_COMPANY_ID):
        super().__init__()
        self.company_id = company_id
        WORKSPACE_WINDOWS[self.company_id] = self
        self.con = connect()
        init_db(self.con)
        self.pages: dict[str, int] = {}
        self.nav_buttons: dict[str, QPushButton] = {}
        self.selected_party_id: int | None = None
        self.editing_lock = False
        self.party_editing_lock = False
        self.product_editing_lock = False
        self.daily_report_editing_lock = False
        self._pending_full_refresh = False
        self._operation_busy = False
        self._busy_dots = 0
        self._has_unsaved_changes = False
        self._closing_after_save = False
        self._is_closing = False
        self.current_debt_party_id: int | None = None
        self.debt_history_rows: list = []
        self._undo_stack: list[tuple[int, str, str]] = []
        self._event_logs: list[str] = []
        company_name = "Rayon müştəriləri" if self.company_id == REGION_COMPANY_ID else "Ofis müştəriləri"
        self.setWindowTitle(f"E-Office Borc və Ticarət — {company_name}")
        self.resize(1380, 820)
        self.setStyleSheet(THEME)
        self._build()
        self._log_event("Tətbiq açıldı")
        if self.con.execute("SELECT COUNT(*) AS c FROM parties").fetchone()["c"] > 0:
            created_backup = ensure_daily_backup()
            if created_backup:
                self.status_label.setText(f"Avtomatik backup: {created_backup.name}")
        self.refresh_all()
        if not DB_PATH.exists() or self.con.execute("SELECT COUNT(*) AS c FROM parties").fetchone()["c"] == 0:
            self.start_import()

    def _build(self) -> None:
        root = QWidget()
        self.setCentralWidget(root)
        outer = QHBoxLayout(root)
        outer.setContentsMargins(0, 0, 0, 0)

        sidebar = QFrame()
        sidebar.setObjectName("Sidebar")
        sidebar.setFixedWidth(245)
        side = QVBoxLayout(sidebar)
        title = QLabel("E-Office")
        title.setObjectName("Title")
        side.addWidget(title)
        subtitle = QLabel("Canlı borc və satış paneli")
        subtitle.setObjectName("Muted")
        side.addWidget(subtitle)
        self.dashboard_btn = QPushButton("Dashboard")
        self.region_btn = QPushButton("Ofislər" if self.company_id == REGION_COMPANY_ID else "Rayonlar")
        self.parties_btn = QPushButton("Müştərilər")
        self.debt_btn = QPushButton("Borc artımı")
        self.products_btn = QPushButton("Məhsullar / Anbar")
        self.reports_btn = QPushButton("Hesabatlar")
        self.io_btn = QPushButton("Import / Export")
        self.settings_btn = QPushButton("Ayarlar")
        for btn in (self.dashboard_btn, self.region_btn, self.parties_btn, self.debt_btn, self.products_btn, self.reports_btn, self.io_btn, self.settings_btn):
            side.addWidget(btn)
        side.addStretch()
        self.status_label = QLabel("Hazır")
        self.status_label.setObjectName("Muted")
        side.addWidget(self.status_label)
        outer.addWidget(sidebar)

        self.stack = QStackedWidget()
        outer.addWidget(self.stack)
        self.stack_opacity = QGraphicsOpacityEffect(self.stack)
        self.stack_opacity.setOpacity(1.0)
        self.stack.setGraphicsEffect(self.stack_opacity)
        self.stack_fade = QPropertyAnimation(self.stack_opacity, b"opacity", self)
        self.stack_fade.setDuration(220)
        self.stack_fade.setEasingCurve(QEasingCurve.InOutCubic)
        self._dashboard_page()
        self._parties_page()
        self._customer_detail_page()
        self._debt_increase_page()
        self._products_page()
        self._reports_page()
        self._io_page()
        self._settings_page()

        self.nav_buttons = {
            "dashboard": self.dashboard_btn,
            "region": self.region_btn,
            "customers": self.parties_btn,
            "debt_increase": self.debt_btn,
            "products": self.products_btn,
            "reports": self.reports_btn,
            "io": self.io_btn,
            "settings": self.settings_btn,
        }
        self.dashboard_btn.clicked.connect(lambda: self.show_page("dashboard"))
        self.region_btn.clicked.connect(self.open_peer_workspace)
        self.parties_btn.clicked.connect(lambda: self.show_page("customers"))
        self.debt_btn.clicked.connect(lambda: self.show_page("debt_increase"))
        self.products_btn.clicked.connect(lambda: self.show_page("products"))
        self.reports_btn.clicked.connect(lambda: self.show_page("reports"))
        self.io_btn.clicked.connect(lambda: self.show_page("io"))
        self.settings_btn.clicked.connect(lambda: self.show_page("settings"))
        self.show_page("dashboard")
        anim = QPropertyAnimation(sidebar, b"maximumWidth", self)
        anim.setStartValue(225)
        anim.setEndValue(245)
        anim.setDuration(850)
        anim.setEasingCurve(QEasingCurve.InOutSine)
        anim.start()
        self._sidebar_anim = anim

        QShortcut(QKeySequence(Qt.Key_Escape), self, self._esc_handler)
        QShortcut(QKeySequence("Ctrl+N"), self, self._ctrl_n_handler)
        QShortcut(QKeySequence("Ctrl+F"), self, self._ctrl_f_handler)
        QShortcut(QKeySequence("Ctrl+Z"), self, self._undo_handler)
        self.party_table.itemActivated.connect(lambda _: self.open_selected_party())
        self._build_busy_overlay()

    def _build_busy_overlay(self) -> None:
        self.busy_overlay = QFrame(self.centralWidget())
        self.busy_overlay.setObjectName("BusyOverlay")
        self.busy_overlay.hide()
        overlay_layout = QVBoxLayout(self.busy_overlay)
        overlay_layout.addStretch()
        center = QHBoxLayout()
        center.addStretch()
        self.busy_label = QLabel("İşlənir")
        self.busy_label.setObjectName("BusyText")
        center.addWidget(self.busy_label)
        center.addStretch()
        overlay_layout.addLayout(center)
        overlay_layout.addStretch()
        self.busy_timer = QTimer(self)
        self.busy_timer.setInterval(350)
        self.busy_timer.timeout.connect(self._pulse_busy_text)
        self._place_busy_overlay()

        self.toast_label = QLabel(self.centralWidget())
        self.toast_label.setObjectName("Toast")
        self.toast_label.hide()
        self.toast_label.setAttribute(Qt.WA_TransparentForMouseEvents, True)
        self.toast_label.setProperty("tone", "info")
        self.toast_opacity = QGraphicsOpacityEffect(self.toast_label)
        self.toast_opacity.setOpacity(0.0)
        self.toast_label.setGraphicsEffect(self.toast_opacity)
        self.toast_anim = QPropertyAnimation(self.toast_opacity, b"opacity", self)
        self.toast_anim.setDuration(220)
        self.toast_anim.setEasingCurve(QEasingCurve.InOutCubic)
        self.toast_hide_timer = QTimer(self)
        self.toast_hide_timer.setSingleShot(True)
        self.toast_hide_timer.timeout.connect(self._hide_toast)

        self._wire_button_micro_feedback()

    def _wire_button_micro_feedback(self) -> None:
        for button in self.findChildren(QPushButton):
            if button.property("micro_wired"):
                continue
            button.setProperty("micro_wired", True)
            button.clicked.connect(lambda _checked=False, b=button: self._button_micro_pulse(b))

    def _button_micro_pulse(self, button: QPushButton) -> None:
        if not button or not button.isVisible():
            return
        effect = button.graphicsEffect()
        if not isinstance(effect, QGraphicsOpacityEffect):
            effect = QGraphicsOpacityEffect(button)
            button.setGraphicsEffect(effect)
        anim = QPropertyAnimation(effect, b"opacity", button)
        anim.setDuration(140)
        anim.setEasingCurve(QEasingCurve.InOutQuad)
        anim.setKeyValueAt(0.0, 1.0)
        anim.setKeyValueAt(0.5, 0.78)
        anim.setKeyValueAt(1.0, 1.0)
        anim.start()
        button._micro_anim = anim

    def _place_busy_overlay(self) -> None:
        if hasattr(self, "busy_overlay") and self.centralWidget():
            self.busy_overlay.setGeometry(self.centralWidget().rect())

    def resizeEvent(self, event):
        super().resizeEvent(event)
        self._place_busy_overlay()
        self._place_toast()
        if hasattr(self, "debt_history_table"):
            self._fit_debt_history_height()

    def _place_toast(self) -> None:
        if not hasattr(self, "toast_label") or not self.centralWidget():
            return
        margin = 16
        hint = self.toast_label.sizeHint()
        width = min(max(hint.width() + 10, 180), max(220, self.centralWidget().width() - 32))
        self.toast_label.setFixedWidth(width)
        x = max(margin, self.centralWidget().width() - width - margin)
        y = max(margin, self.centralWidget().height() - hint.height() - margin)
        self.toast_label.move(x, y)

    def show_toast(self, text: str, duration_ms: int = 2200, tone: str = "info") -> None:
        if not hasattr(self, "toast_label"):
            return
        self.toast_hide_timer.stop()
        self.toast_anim.stop()
        tone = tone if tone in {"info", "success", "warn", "error"} else "info"
        self.toast_label.setProperty("tone", tone)
        self.toast_label.style().unpolish(self.toast_label)
        self.toast_label.style().polish(self.toast_label)
        self.toast_label.setText(text)
        self.toast_label.adjustSize()
        self._place_toast()
        self.toast_label.show()
        self.toast_opacity.setOpacity(0.0)
        self.toast_anim.setStartValue(0.0)
        self.toast_anim.setEndValue(1.0)
        self.toast_anim.start()
        self.toast_hide_timer.start(max(800, duration_ms))

    def _flash_table_row(self, table: QTableWidget, row: int, msec: int = 700) -> None:
        if not table or row < 0 or row >= table.rowCount():
            return
        flash_brush = QBrush(QColor("#dcfce7"))
        previous: list[tuple[int, QBrush]] = []

        old_block = table.blockSignals(True)
        try:
            for col in range(table.columnCount()):
                cell = table.item(row, col)
                if not cell:
                    continue
                previous.append((col, QBrush(cell.background())))
                cell.setBackground(flash_brush)
        finally:
            table.blockSignals(old_block)

        def _restore() -> None:
            restore_old_block = table.blockSignals(True)
            try:
                for col, brush in previous:
                    cell = table.item(row, col)
                    if cell:
                        cell.setBackground(brush)
            finally:
                table.blockSignals(restore_old_block)

        QTimer.singleShot(max(150, msec), _restore)

    def _hide_toast(self) -> None:
        if not hasattr(self, "toast_label"):
            return
        self.toast_anim.stop()
        self.toast_anim.setStartValue(self.toast_opacity.opacity())
        self.toast_anim.setEndValue(0.0)
        self.toast_anim.start()

    def _set_busy(self, busy: bool, message: str = "İşlənir") -> bool:
        if busy and self._operation_busy:
            self.status_label.setText("Əməliyyat artıq davam edir")
            return False
        self._operation_busy = busy
        if busy:
            self._busy_dots = 0
            self.busy_label.setText(message)
            self.busy_overlay.show()
            self.busy_overlay.raise_()
            self.busy_timer.start()
            QApplication.setOverrideCursor(Qt.WaitCursor)
        else:
            self.busy_timer.stop()
            self.busy_overlay.hide()
            QApplication.restoreOverrideCursor()
        for button in getattr(self, "action_buttons", []):
            button.setEnabled(not busy)
        return True

    def _pulse_busy_text(self) -> None:
        self._busy_dots = (self._busy_dots + 1) % 4
        base = self.busy_label.text().rstrip(".")
        self.busy_label.setText(base + "." * self._busy_dots)

    def _log_event(self, message: str) -> None:
        stamp = datetime.now().strftime("%H:%M:%S")
        line = f"[{stamp}] {message}"
        self._event_logs.append(line)
        if len(self._event_logs) > 200:
            self._event_logs = self._event_logs[-200:]
        if hasattr(self, "event_log_box"):
            self.event_log_box.setPlainText("\n".join(self._event_logs))
            self.event_log_box.verticalScrollBar().setValue(self.event_log_box.verticalScrollBar().maximum())

    def _mark_dirty(self, reason: str = "Dəyişiklik var") -> None:
        self._has_unsaved_changes = True
        self.status_label.setText(reason)
        self._log_event(reason)

    def _ensure_connection(self) -> bool:
        if self._is_closing:
            return False
        try:
            self.con.execute("SELECT 1").fetchone()
            return True
        except sqlite3.ProgrammingError as exc:
            if "closed" not in str(exc).lower():
                raise
            self.con = connect()
            init_db(self.con)
            self._log_event("Bağlı DB bağlantısı yenidən açıldı")
            return True

    def _save_pending_changes(self, message: str = "Zəhmət olmasa gözləyin") -> bool:
        self._set_busy(True, message)
        QApplication.processEvents()
        try:
            recompute_balances(self.con)
            self.con.commit()
            self.con.execute("PRAGMA wal_checkpoint(TRUNCATE)")
            integrity = self.con.execute("PRAGMA integrity_check").fetchone()
            if integrity and str(integrity[0]).lower() != "ok":
                raise RuntimeError(f"DB integrity_check: {integrity[0]}")
            self._has_unsaved_changes = False
            self.status_label.setText("Dəyişikliklər yadda saxlanıldı")
            self._log_event("Dəyişikliklər yadda saxlanıldı")
            return True
        except Exception as exc:
            try:
                self.con.rollback()
            except Exception:
                pass
            QMessageBox.critical(self, "Yadda saxlama xətası", f"Dəyişikliklər tam saxlanılmadı:\n{exc}")
            self.status_label.setText("Yadda saxlama xətası")
            return False
        finally:
            self._set_busy(False)

    def closeEvent(self, event) -> None:
        self._is_closing = True
        if self._operation_busy:
            self._is_closing = False
            QMessageBox.information(self, "Gözləyin", "Əməliyyat davam edir. Zəhmət olmasa bitməsini gözləyin.")
            event.ignore()
            return
        if not self._has_unsaved_changes or self._closing_after_save:
            try:
                self.con.commit()
                self.con.close()
            except Exception:
                pass
            if WORKSPACE_WINDOWS.get(self.company_id) is self:
                WORKSPACE_WINDOWS.pop(self.company_id, None)
            event.accept()
            return
        dialog = QMessageBox(self)
        dialog.setWindowTitle("Dəyişikliklər yadda saxlanılsın?")
        dialog.setText("Bu sessiyada dəyişikliklər var.\n\nÇıxışdan əvvəl dəyişikliklər yadda saxlanılsın?")
        yes_btn = dialog.addButton("Bəli", QMessageBox.YesRole)
        no_btn = dialog.addButton("Xeyr", QMessageBox.NoRole)
        cancel_btn = dialog.addButton("Ləğv et", QMessageBox.RejectRole)
        dialog.setDefaultButton(yes_btn)
        dialog.exec()
        clicked = dialog.clickedButton()
        if clicked == cancel_btn:
            self._is_closing = False
            event.ignore()
            return
        if clicked == yes_btn:
            event.ignore()
            if not self._save_pending_changes("Zəhmət olmasa gözləyin"):
                self._is_closing = False
                return
            self._closing_after_save = True
            QTimer.singleShot(0, self.close)
            return
        if clicked != no_btn:
            self._is_closing = False
            event.ignore()
            return
        try:
            self.con.rollback()
            self.con.close()
        except Exception:
            pass
        if WORKSPACE_WINDOWS.get(self.company_id) is self:
            WORKSPACE_WINDOWS.pop(self.company_id, None)
        event.accept()

    def _register_page(self, key: str, page: QWidget) -> None:
        self.pages[key] = self.stack.addWidget(page)

    def _raise_workspace_window(self, window: "MainWindow") -> None:
        if window.isMinimized():
            window.showNormal()
        else:
            window.show()
        window.raise_()
        window.activateWindow()

    def open_peer_workspace(self) -> None:
        target_company_id = OFFICE_COMPANY_ID if self.company_id == REGION_COMPANY_ID else REGION_COMPANY_ID
        existing = WORKSPACE_WINDOWS.get(target_company_id)
        if existing is not None and not existing._is_closing:
            self._raise_workspace_window(existing)
            self._log_event("Mövcud workspace pəncərəsi önə gətirildi")
            return
        window = MainWindow(company_id=target_company_id)
        WORKSPACE_WINDOWS[target_company_id] = window
        window.show()
        window.raise_()
        window.activateWindow()
        label = "Ofis" if target_company_id == OFFICE_COMPANY_ID else "Rayon"
        self._log_event(f"{label} workspace pəncərəsi açıldı")

    def show_page(self, key: str) -> None:
        if key not in self.pages:
            return
        self._animate_page_switch()
        self.stack.setCurrentIndex(self.pages[key])
        for name, button in self.nav_buttons.items():
            active = name == key or (key == "customer_detail" and name == "customers")
            button.setProperty("active", active)
            button.style().unpolish(button)
            button.style().polish(button)
        if key == "io":
            self.load_import_history()
            self.load_backups()
        if key == "reports":
            self.load_reports()
        if self._pending_full_refresh and key in ("dashboard", "customers", "debt_increase"):
            self._pending_full_refresh = False
            if key == "dashboard":
                self.load_dashboard()
            elif key == "customers":
                self.load_parties()
            elif key == "debt_increase":
                self.load_debt_customers()

    def _animate_page_switch(self) -> None:
        if not hasattr(self, "stack_fade"):
            return
        self.stack_fade.stop()
        self.stack_opacity.setOpacity(0.78)
        self.stack_fade.setStartValue(0.78)
        self.stack_fade.setEndValue(1.0)
        self.stack_fade.start()

    def _period_combo(self) -> QComboBox:
        combo = QComboBox()
        for label, key in PERIODS.items():
            combo.addItem(label, key)
        combo.setCurrentText("Aylıq")
        return combo

    def _dashboard_page(self) -> None:
        page = QWidget()
        layout = QVBoxLayout(page)
        layout.setContentsMargins(18, 16, 18, 14)
        layout.setSpacing(12)
        top = QHBoxLayout()
        header_wrap = QVBoxLayout()
        header_wrap.setSpacing(2)
        header = QLabel("Dashboard")
        header.setObjectName("Title")
        subtitle = QLabel("Canlı maliyyə görünüşü və borc dinamikası")
        subtitle.setObjectName("Muted")
        header_wrap.addWidget(header)
        header_wrap.addWidget(subtitle)
        self.dashboard_period = self._period_combo()
        top.addLayout(header_wrap)
        top.addStretch()
        top.addWidget(QLabel("Period"))
        top.addWidget(self.dashboard_period)
        layout.addLayout(top)

        cards = QGridLayout()
        cards.setHorizontalSpacing(12)
        cards.setVerticalSpacing(12)
        self.card_parties = StatCard("Müştəri/ofis", "#0d9488")
        self.card_entries = StatCard("Əməliyyat", "#0284c7")
        self.card_receivable = StatCard("Bizə borc", "#16a34a")
        self.card_payable = StatCard("Bizim borc / avans", "#d97706")
        self.card_period_in = StatCard("Ümumi giriş", "#22c55e")
        self.card_period_out = StatCard("Ümumi çıxış", "#0891b2")
        self.card_period_net = StatCard("Period net", "#7c3aed")
        self.card_period_count = StatCard("Period aktivlik", "#0f766e")
        for i, card in enumerate(
            [
                self.card_parties,
                self.card_entries,
                self.card_receivable,
                self.card_payable,
                self.card_period_in,
                self.card_period_out,
                self.card_period_net,
                self.card_period_count,
            ]
        ):
            cards.addWidget(card, i // 4, i % 4)
        layout.addLayout(cards)

        lower = QHBoxLayout()
        lower.setSpacing(14)
        self.main_chart = LineChart("Borc hərəkəti")
        lower.addWidget(self.main_chart, 2)
        side = QVBoxLayout()
        side.setSpacing(10)

        top_panel = QFrame()
        top_panel.setObjectName("DashboardPanel")
        top_panel_layout = QVBoxLayout(top_panel)
        top_panel_layout.setContentsMargins(10, 10, 10, 10)
        top_title = QLabel("Ən böyük borclular")
        top_title.setObjectName("Section")
        top_panel_layout.addWidget(top_title)
        self.top_table = SheetTable(0, 4)
        self.top_table.setHorizontalHeaderLabels(["Kod", "Ad", "Tip", "Cəmi"])
        enable_header_rename(self.top_table)
        enable_column_autofit(self.top_table, "dashboard_top")
        self._fit_dashboard_table(self.top_table)
        self.top_table.verticalHeader().setDefaultSectionSize(42)
        self.top_table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.top_table.cellDoubleClicked.connect(self._open_party_from_top_table)
        top_panel_layout.addWidget(self.top_table, 1)
        side.addWidget(top_panel, 3)

        template_panel = QFrame()
        template_panel.setObjectName("DashboardPanel")
        template_panel_layout = QVBoxLayout(template_panel)
        template_panel_layout.setContentsMargins(10, 10, 10, 10)
        template_title = QLabel("Şablon bölgüsü")
        template_title.setObjectName("Section")
        template_panel_layout.addWidget(template_title)
        self.template_table = SheetTable(0, 3)
        self.template_table.setHorizontalHeaderLabels(["Şablon", "Say", "Cəmi"])
        enable_header_rename(self.template_table)
        enable_column_autofit(self.template_table, "dashboard_templates")
        self._fit_dashboard_table(self.template_table)
        self.template_table.verticalHeader().setDefaultSectionSize(40)
        self.template_table.setEditTriggers(QAbstractItemView.DoubleClicked | QAbstractItemView.EditKeyPressed)
        template_panel_layout.addWidget(self.template_table, 1)
        side.addWidget(template_panel, 2)
        self._apply_panel_shadow(top_panel)
        self._apply_panel_shadow(template_panel)
        lower.addLayout(side, 2)
        layout.addLayout(lower, 1)
        for card in (
            self.card_parties,
            self.card_entries,
            self.card_receivable,
            self.card_payable,
            self.card_period_in,
            self.card_period_out,
            self.card_period_net,
            self.card_period_count,
        ):
            self._apply_panel_shadow(card, blur=20, y_offset=3, alpha=55)
        self.dashboard_period.currentIndexChanged.connect(self.load_dashboard)
        self._register_page("dashboard", page)

    def _fit_dashboard_table(self, table: QTableWidget) -> None:
        table.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        table.setVerticalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        table.setSizeAdjustPolicy(QAbstractScrollArea.AdjustIgnored)
        table.setProperty("dashboard_stretch_table", True)
        table.setMinimumHeight(140)
        table.setSizePolicy(QSizePolicy.Expanding, QSizePolicy.Expanding)
        header = table.horizontalHeader()
        header.setStretchLastSection(True)
        header.setSectionResizeMode(QHeaderView.Stretch)

    def _apply_panel_shadow(self, widget: QWidget, blur: int = 24, y_offset: int = 4, alpha: int = 40) -> None:
        # NOTE:
        # QGraphicsDropShadowEffect on dashboard cards/panels triggers repaint loops
        # on some systems (QPainter::begin / Painter not active spam) and widgets
        # appear/disappear on hover. Keep this as a no-op for stable rendering.
        _ = (widget, blur, y_offset, alpha)
        return

    def _parties_page(self) -> None:
        page = QWidget()
        layout = QVBoxLayout(page)
        top = QHBoxLayout()
        title = QLabel("Müştərilər")
        title.setObjectName("Title")
        self.search = QLineEdit()
        self.search.setPlaceholderText("Kod, ad, şablon və borc üzrə axtar...")
        self.template_filter = QComboBox()
        self.template_filter.addItem("Bütün şablonlar", "")
        for key, template in TEMPLATES.items():
            self.template_filter.addItem(template.name, key)
        self.debt_filter = QComboBox()
        self.debt_filter.addItem("Bütün saldo", "all")
        self.debt_filter.addItem("Borclu (cəmi > 0)", "debt")
        self.debt_filter.addItem("Alacaqlı (cəmi < 0)", "credit")
        self.debt_filter.addItem("Sıfır saldo", "zero")
        new_btn = QPushButton("Yeni müştəri")
        new_btn.setObjectName("Primary")
        detail_btn = QPushButton("Müştəri məlumatlarına bax")
        detail_btn.setObjectName("Accent")
        print_btn = QPushButton("Müştəriləri çap et")
        print_btn.setObjectName("Warn")
        export_btn = QPushButton("Müştərini export et")
        export_btn.setObjectName("Accent")
        top.addWidget(title)
        top.addWidget(self.search, 2)
        top.addWidget(self.template_filter)
        top.addWidget(self.debt_filter)
        top.addWidget(new_btn)
        top.addWidget(detail_btn)
        top.addWidget(print_btn)
        top.addWidget(export_btn)
        layout.addLayout(top)

        self.party_table = SheetTable(0, 9)
        self.party_table.setHorizontalHeaderLabels(["ID", "Kod", "", "Ad", "Şablon", "Yeni borc", "Köhnə borc", "Cəmi", "Son tarix"])
        enable_header_rename(self.party_table)
        self.party_table.setColumnHidden(0, True)
        self.party_table.setAlternatingRowColors(True)
        self.party_table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.party_table.setEditTriggers(QAbstractItemView.DoubleClicked | QAbstractItemView.EditKeyPressed)
        enable_column_autofit(self.party_table, "parties")
        self.party_table.verticalHeader().setDefaultSectionSize(48)
        layout.addWidget(self.party_table)
        self._register_page("customers", page)

        self._search_timer = QTimer()
        self._search_timer.setSingleShot(True)
        self._search_timer.setInterval(300)
        self._search_timer.timeout.connect(self.load_parties)
        self.search.textChanged.connect(self._search_timer.start)
        self.template_filter.currentIndexChanged.connect(self.load_parties)
        self.debt_filter.currentIndexChanged.connect(self.load_parties)
        self.party_table.itemSelectionChanged.connect(self.capture_selected_party)
        self.party_table.itemChanged.connect(self.party_cell_changed)
        self.party_table.cellDoubleClicked.connect(
            lambda r, c: self.open_selected_party() if c not in PARTY_EDIT_COLUMNS else None
        )
        new_btn.clicked.connect(self.create_party_dialog)
        detail_btn.clicked.connect(self.open_selected_party)
        print_btn.clicked.connect(self.print_customers)
        export_btn.clicked.connect(self.export_selected_party)
        self.party_table._delete_row_callback = self.delete_selected_parties
        enable_table_context_menu(self.party_table, self.create_party_dialog, self.delete_selected_parties)

    def _customer_detail_page(self) -> None:
        page = QWidget()
        layout = QVBoxLayout(page)
        top = QHBoxLayout()
        back_btn = QPushButton("Geri")
        back_btn.setObjectName("Accent")
        self.party_title = QLabel("Müştəri seçin")
        self.party_title.setObjectName("Title")
        self.party_badge = QLabel("")
        self.party_badge.setObjectName("Badge")
        add_row = QPushButton("Sətir əlavə et")
        add_row.setObjectName("Primary")
        add_col = QPushButton("Sütun əlavə et")
        add_col.setObjectName("Accent")
        del_row = QPushButton("Seçilən sətiri sil")
        del_row.setObjectName("Warn")
        del_col = QPushButton("Seçilən sütunu sil")
        del_col.setObjectName("Warn")
        export_btn = QPushButton("Excel export")
        export_btn.setObjectName("Accent")
        print_btn = QPushButton("Çap et")
        print_btn.setObjectName("Warn")
        for widget in (back_btn, self.party_title, self.party_badge):
            top.addWidget(widget)
        top.addStretch()
        for widget in (add_row, add_col, del_row, del_col, export_btn, print_btn):
            top.addWidget(widget)
        layout.addLayout(top)

        summary = QHBoxLayout()
        self.party_total = StatCard("Qalıq", "#dc2626")
        self.party_in = StatCard("Ümumi mədaxil", "#16a34a")
        self.party_out = StatCard("Ümumi borc", "#dc2626")
        self.party_entry_count = StatCard("Əməliyyat")
        for card in (self.party_total, self.party_in, self.party_out, self.party_entry_count):
            summary.addWidget(card)
        layout.addLayout(summary)
        self.party_status = QLabel("Status: -")
        self.party_status.setObjectName("Muted")
        layout.addWidget(self.party_status)

        self.detail_tabs = QTabWidget()
        self.ledger_table = SheetTable(0, 16)
        self.ledger_table.setHorizontalHeaderLabels(
            ["ID", "Tarix", "Məhsul/Məzmun", "En", "Uzunluq", "Giriş say", "Çıxış say", "Kvm", "Qiymət", "Məbləğ giriş", "Məbləğ çıxış", "Ölçü", "S/N", "Qeyd", "Digər 1", "Digər 2"]
        )
        enable_header_rename(self.ledger_table)
        self.ledger_table.setColumnHidden(0, True)
        enable_column_autofit(self.ledger_table, "customer_detail_ledger")
        enable_header_insert_controls(self.ledger_table)
        self.ledger_table._insert_row_callback = self.insert_customer_row_at
        self.product_delegate = ProductCompleterDelegate(self.product_names, self.ledger_table)
        self.ledger_table.setItemDelegateForColumn(2, self.product_delegate)
        self.ledger_table.verticalHeader().setDefaultSectionSize(42)
        self.ledger_table.setEditTriggers(QAbstractItemView.DoubleClicked | QAbstractItemView.EditKeyPressed | QAbstractItemView.AnyKeyPressed)
        self.notes_table = SheetTable(0, 4)
        self.notes_table.setHorizontalHeaderLabels(["Tarix", "Hadisə", "Tip", ""])
        self.notes_table.setColumnHidden(3, True)
        self.notes_table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.notes_table.verticalHeader().setDefaultSectionSize(40)
        enable_column_autofit(self.notes_table, "customer_detail_notes")
        self.daily_report_table = SheetTable(0, 6)
        self.daily_report_table.setHorizontalHeaderLabels(["Tarix", "Ofis borcu", "Region borcu", "Ödəniş", "Balans", "Qeyd"])
        enable_header_rename(self.daily_report_table)
        enable_column_autofit(self.daily_report_table, "customer_daily_reports")
        self.daily_report_table.setEditTriggers(QAbstractItemView.DoubleClicked | QAbstractItemView.EditKeyPressed)
        self.detail_tabs.addTab(self.ledger_table, "Tarixçə")
        self.detail_tabs.addTab(self.notes_table, "Log qeydləri")
        self.detail_tabs.addTab(self.daily_report_table, "Günlük hesabat")
        layout.addWidget(self.detail_tabs)
        self._register_page("customer_detail", page)

        back_btn.clicked.connect(lambda: self.show_page("customers"))
        add_row.clicked.connect(self.add_customer_row)
        add_col.clicked.connect(self.add_customer_column)
        del_row.clicked.connect(self.delete_selected_customer_rows)
        del_col.clicked.connect(self.delete_selected_customer_columns)
        export_btn.clicked.connect(self.export_selected_party)
        print_btn.clicked.connect(self.print_selected_customer)
        self.ledger_table.itemChanged.connect(self.ledger_cell_changed)
        self.daily_report_table.itemChanged.connect(self.daily_report_cell_changed)
        self.ledger_table._delete_row_callback = self.delete_selected_customer_rows
        enable_table_context_menu(self.ledger_table, self.add_customer_row, self.delete_selected_customer_rows)

    def _debt_increase_page(self) -> None:
        page = QWidget()
        layout = QVBoxLayout(page)
        top = QHBoxLayout()
        title = QLabel("Borc artımı")
        title.setObjectName("Title")
        self.debt_search = QLineEdit()
        self.debt_search.setPlaceholderText("Müştəri kodu və ya adı...")
        open_btn = QPushButton("Müştəriyə keç")
        open_btn.setObjectName("Accent")
        export_date_btn = QPushButton("Seçilən tarixi export et")
        export_date_btn.setObjectName("Accent")
        print_date_btn = QPushButton("Seçilən tarixi çap et")
        print_date_btn.setObjectName("Warn")
        print_history_btn = QPushButton("Borc tarixçəsini çap et")
        print_history_btn.setObjectName("Warn")
        top.addWidget(title)
        top.addWidget(self.debt_search, 1)
        top.addWidget(export_date_btn)
        top.addWidget(print_date_btn)
        top.addWidget(print_history_btn)
        top.addWidget(open_btn)
        layout.addLayout(top)

        split = QSplitter()
        self.debt_customer_table = SheetTable(0, 5)
        self.debt_customer_table.setHorizontalHeaderLabels(["ID", "Kod", "Ad", "Cari cəmi", "Son tarix"])
        self.debt_customer_table.setColumnHidden(0, True)
        self.debt_customer_table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.debt_customer_table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        enable_column_autofit(self.debt_customer_table, "debt_customers")

        right_panel = QWidget()
        right_layout = QVBoxLayout(right_panel)
        right_layout.setContentsMargins(0, 0, 0, 0)
        right_layout.setSpacing(8)

        self.debt_party_header = QLabel("Müştəri seçin")
        self.debt_party_header.setObjectName("Section")
        right_layout.addWidget(self.debt_party_header)

        cards_row = QHBoxLayout()
        cards_row.setSpacing(10)
        self.debt_card_balance = StatCard("Qalıq", "#dc2626")
        self.debt_card_out = StatCard("Ümumi borc", "#dc2626")
        self.debt_card_in = StatCard("Ümumi mədaxil", "#16a34a")
        self.debt_card_count = StatCard("Əməliyyat sayı", "#60a5fa")
        for card in (self.debt_card_balance, self.debt_card_out, self.debt_card_in, self.debt_card_count):
            cards_row.addWidget(card)
        right_layout.addLayout(cards_row)
        self.debt_status = QLabel("Status: -")
        self.debt_status.setObjectName("Muted")
        right_layout.addWidget(self.debt_status)

        filter_row = QHBoxLayout()
        filter_label = QLabel("Tarix filteri")
        filter_label.setObjectName("Muted")
        self.debt_date_from = QLineEdit()
        self.debt_date_from.setPlaceholderText("Başlanğıc: 01.05.2026")
        self.debt_date_to = QLineEdit()
        self.debt_date_to.setPlaceholderText("Son: 24.05.2026")
        apply_date_filter_btn = QPushButton("Tətbiq et")
        apply_date_filter_btn.setObjectName("Accent")
        clear_date_filter_btn = QPushButton("Təmizlə")
        filter_row.addWidget(filter_label)
        filter_row.addWidget(self.debt_date_from)
        filter_row.addWidget(self.debt_date_to)
        filter_row.addWidget(apply_date_filter_btn)
        filter_row.addWidget(clear_date_filter_btn)
        right_layout.addLayout(filter_row)

        self.debt_history_table = SheetTable(0, 7)
        self.debt_history_table.setHorizontalHeaderLabels(["Tarix", "Bax", "Net dəyişiklik", "Giriş (ödəniş)", "Çıxış (borc)", "Əməliyyat", "Qısa məzmun"])
        self.debt_history_table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.debt_history_table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.debt_history_table.verticalHeader().setDefaultSectionSize(44)
        enable_column_autofit(self.debt_history_table, "debt_history")
        self.debt_history_table.setTextElideMode(Qt.ElideRight)
        self.debt_history_table.horizontalHeader().setStretchLastSection(True)
        for section, width in enumerate((118, 92, 150, 130, 120, 96)):
            self.debt_history_table.setColumnWidth(section, width)

        self.debt_date_header = QLabel("Tarix seçin")
        self.debt_date_header.setObjectName("Section")
        self.debt_date_hint = QLabel("Seçilən tarix üzrə məhsul və ödəniş detalları burada görünəcək.")
        self.debt_date_hint.setObjectName("Muted")
        self.debt_detail_table = SheetTable(0, 10)
        self.debt_detail_table.setHorizontalHeaderLabels(["ID", "Məhsul/Məzmun", "Giriş", "Çıxış", "Qiymət", "Məbləğ giriş", "Məbləğ çıxış", "Ölçü", "S/N", "Qeyd"])
        self.debt_detail_table.setColumnHidden(0, True)
        self.debt_detail_table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.debt_detail_table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.debt_detail_table.verticalHeader().setDefaultSectionSize(38)
        enable_column_autofit(self.debt_detail_table, "debt_date_details")

        detail_panel = QWidget()
        detail_layout = QVBoxLayout(detail_panel)
        detail_layout.setContentsMargins(0, 0, 0, 0)
        detail_layout.setSpacing(6)
        detail_layout.addWidget(self.debt_date_header)
        detail_layout.addWidget(self.debt_date_hint)
        detail_layout.addWidget(self.debt_detail_table)

        self.debt_history_split = QSplitter(Qt.Vertical)
        self.debt_history_split.addWidget(self.debt_history_table)
        self.debt_history_split.addWidget(detail_panel)
        self.debt_history_split.setCollapsible(0, False)
        self.debt_history_split.setCollapsible(1, False)
        self.debt_history_split.setStretchFactor(0, 0)
        self.debt_history_split.setStretchFactor(1, 1)
        self.debt_history_split.setSizes([240, 520])
        right_layout.addWidget(self.debt_history_split, 1)

        split.addWidget(self.debt_customer_table)
        split.addWidget(right_panel)
        split.setSizes([420, 980])
        layout.addWidget(split)
        self._register_page("debt_increase", page)

        self._debt_search_timer = QTimer()
        self._debt_search_timer.setSingleShot(True)
        self._debt_search_timer.setInterval(300)
        self._debt_search_timer.timeout.connect(self.load_debt_customers)
        self.debt_search.textChanged.connect(self._debt_search_timer.start)
        self.debt_customer_table.itemSelectionChanged.connect(self.load_selected_debt_history)
        self.debt_history_table.itemSelectionChanged.connect(self.load_selected_debt_date_details)
        self.debt_customer_table.cellDoubleClicked.connect(lambda _r, _c: self.open_debt_customer())
        self.debt_detail_table.cellDoubleClicked.connect(lambda _r, _c: self.open_debt_customer())
        open_btn.clicked.connect(self.open_debt_customer)
        export_date_btn.clicked.connect(self.export_selected_debt_date)
        print_date_btn.clicked.connect(self.print_selected_debt_date)
        print_history_btn.clicked.connect(self.print_selected_debt_history)
        apply_date_filter_btn.clicked.connect(self.apply_debt_date_filter)
        clear_date_filter_btn.clicked.connect(self.clear_debt_date_filter)
        self.debt_date_from.returnPressed.connect(self.apply_debt_date_filter)
        self.debt_date_to.returnPressed.connect(self.apply_debt_date_filter)

    def _products_page(self) -> None:
        page = QWidget()
        layout = QVBoxLayout(page)
        top = QHBoxLayout()
        title = QLabel("Məhsullar / Anbar")
        title.setObjectName("Title")
        self.product_search = QLineEdit()
        self.product_search.setPlaceholderText("Məhsul axtar...")
        add_btn = QPushButton("Məhsul əlavə et")
        add_btn.setObjectName("Primary")
        del_btn = QPushButton("Məhsul sil")
        del_btn.setObjectName("Warn")
        top.addWidget(title)
        top.addWidget(self.product_search, 1)
        top.addWidget(add_btn)
        top.addWidget(del_btn)
        layout.addLayout(top)
        self.product_table = SheetTable(0, 10)
        self.product_table.setHorizontalHeaderLabels(["ID", "Ad", "Kateqoriya", "Vahid", "Say", "Son qiymət", "Hərəkət", "Son istifadə", "Qeyd", "Yenilənib"])
        enable_header_rename(self.product_table)
        self.product_table.setColumnHidden(0, True)
        enable_column_autofit(self.product_table, "products")
        self.product_table.verticalHeader().setDefaultSectionSize(42)
        self.product_table.setEditTriggers(QAbstractItemView.DoubleClicked | QAbstractItemView.EditKeyPressed | QAbstractItemView.AnyKeyPressed)

        self.product_history_label = QLabel("Məhsul seçin")
        self.product_history_label.setObjectName("Section")
        self.product_history_hint = QLabel("Seçilən məhsulun müştərilər üzrə son hərəkətləri burada görünəcək.")
        self.product_history_hint.setObjectName("Muted")
        self.product_history_table = SheetTable(0, 9)
        self.product_history_table.setHorizontalHeaderLabels(["Tarix", "Kod", "Müştəri", "Giriş", "Çıxış", "Qiymət", "Məbləğ giriş", "Məbləğ çıxış", "Qeyd"])
        self.product_history_table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.product_history_table.setSelectionBehavior(QAbstractItemView.SelectRows)
        enable_column_autofit(self.product_history_table, "product_history")

        history_panel = QWidget()
        history_layout = QVBoxLayout(history_panel)
        history_layout.setContentsMargins(0, 0, 0, 0)
        history_layout.addWidget(self.product_history_label)
        history_layout.addWidget(self.product_history_hint)
        history_layout.addWidget(self.product_history_table)

        product_split = QSplitter(Qt.Vertical)
        product_split.addWidget(self.product_table)
        product_split.addWidget(history_panel)
        product_split.setSizes([520, 260])
        layout.addWidget(product_split)
        self._register_page("products", page)
        self._product_search_timer = QTimer()
        self._product_search_timer.setSingleShot(True)
        self._product_search_timer.setInterval(300)
        self._product_search_timer.timeout.connect(self.load_products)
        self.product_search.textChanged.connect(self._product_search_timer.start)
        self.product_table.itemChanged.connect(self.product_cell_changed)
        self.product_table.itemSelectionChanged.connect(self.load_selected_product_history)
        self.product_table.cellDoubleClicked.connect(lambda _r, _c: self.load_selected_product_history())
        self.product_table._delete_row_callback = self.delete_selected_products
        add_btn.clicked.connect(self.add_product_row)
        del_btn.clicked.connect(self.delete_selected_products)
        enable_table_context_menu(self.product_table, self.add_product_row, self.delete_selected_products)

    def _reports_page(self) -> None:
        page = QWidget()
        layout = QVBoxLayout(page)
        top = QHBoxLayout()
        title = QLabel("Hesabatlar")
        title.setObjectName("Title")
        report_print_btn = QPushButton("Çap et")
        report_print_btn.setObjectName("Warn")
        report_pdf_btn = QPushButton("Ağıllı PDF")
        report_pdf_btn.setObjectName("Warn")
        report_export_btn = QPushButton("Excel export")
        report_export_btn.setObjectName("Accent")
        top.addWidget(title)
        top.addStretch()
        top.addWidget(report_print_btn)
        top.addWidget(report_pdf_btn)
        top.addWidget(report_export_btn)
        layout.addLayout(top)
        self.report_tabs = QTabWidget()
        self.report_tables: dict[str, QTableWidget] = {}
        for label, key in PERIODS.items():
            table = SheetTable(0, 7)
            table.setHorizontalHeaderLabels(["Kod", "Ad", "Şablon", "Ödəniş/Giriş", "Borc/Çıxış", "Period fərqi", "Cari cəmi"])
            enable_header_rename(table)
            enable_column_autofit(table, f"reports_{key}")
            table.verticalHeader().setDefaultSectionSize(42)
            table.setEditTriggers(QAbstractItemView.NoEditTriggers)
            table.cellDoubleClicked.connect(self._open_party_from_report_row)
            self.report_tables[key] = table
            self.report_tabs.addTab(table, label)

        overall_table = SheetTable(0, 13)
        overall_table.setHorizontalHeaderLabels([
            "Kod", "Ad", "Şablon", "Giriş", "Çıxış",
            "Ofis borcu", "Region borcu", "Ödəniş", "Balans",
            "Son ödəniş", "Son borc", "Borc etiketi", "Cəmi"
        ])
        enable_header_rename(overall_table)
        enable_column_autofit(overall_table, "reports_overall")
        overall_table.verticalHeader().setDefaultSectionSize(42)
        overall_table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        overall_table.cellDoubleClicked.connect(self._open_party_from_report_row)
        self.report_tables[OVERALL_REPORT_KEY] = overall_table
        self.report_tabs.addTab(overall_table, "Ümumi hesabat")

        layout.addWidget(self.report_tabs)
        self._register_page("reports", page)
        report_print_btn.clicked.connect(self.print_current_report_tab)
        report_pdf_btn.clicked.connect(self.print_current_report_tab)
        report_export_btn.clicked.connect(self.export_current_report_tab)

    def _io_page(self) -> None:
        page = QWidget()
        layout = QVBoxLayout(page)
        title = QLabel("Import / Export")
        title.setObjectName("Title")
        layout.addWidget(title)
        actions = QHBoxLayout()
        import_btn = QPushButton("Ofislər.xlsx import et")
        import_btn.setObjectName("Primary")
        pick_btn = QPushButton("Fərqli Excel seç")
        pick_btn.setObjectName("Primary")
        export_btn = QPushButton("Stilizə Excel export")
        export_btn.setObjectName("Accent")
        template_btn = QPushButton("Şablon faylı yüklə")
        template_btn.setObjectName("Accent")
        backup_btn = QPushButton("DB backup")
        backup_btn.setObjectName("Warn")
        restore_selected_btn = QPushButton("Seçilən backupu bərpa et")
        restore_selected_btn.setObjectName("Warn")
        self.action_buttons = [import_btn, pick_btn, export_btn, template_btn, backup_btn, restore_selected_btn]
        actions.addWidget(import_btn)
        actions.addWidget(pick_btn)
        actions.addWidget(export_btn)
        actions.addWidget(template_btn)
        actions.addWidget(backup_btn)
        actions.addWidget(restore_selected_btn)
        actions.addStretch()
        layout.addLayout(actions)
        self.io_log = QLabel("")
        self.io_log.setObjectName("Muted")
        layout.addWidget(self.io_log)

        log_label = QLabel("Sistem logları")
        log_label.setObjectName("Section")
        layout.addWidget(log_label)
        self.event_log_box = QTextEdit()
        self.event_log_box.setReadOnly(True)
        self.event_log_box.setPlaceholderText("Burada edit, save və connection event-ləri görünəcək")
        self.event_log_box.setMinimumHeight(130)
        layout.addWidget(self.event_log_box)

        hist_label = QLabel("Import tarixçəsi")
        hist_label.setObjectName("Section")
        layout.addWidget(hist_label)
        self.import_history_table = SheetTable(0, 5)
        self.import_history_table.setHorizontalHeaderLabels(["Fayl", "Tarix", "Status", "Sətir sayı", "Xəta"])
        enable_column_autofit(self.import_history_table, "import_history")
        self.import_history_table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.import_history_table.setAlternatingRowColors(True)
        layout.addWidget(self.import_history_table)
        backup_label = QLabel("Backup siyahısı")
        backup_label.setObjectName("Section")
        layout.addWidget(backup_label)
        self.backup_table = SheetTable(0, 4)
        self.backup_table.setHorizontalHeaderLabels(["Tarix", "Fayl", "Ölçü", "Yol"])
        self.backup_table.setColumnHidden(3, True)
        self.backup_table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.backup_table.setSelectionBehavior(QAbstractItemView.SelectRows)
        self.backup_table.setAlternatingRowColors(True)
        enable_column_autofit(self.backup_table, "backup_history")
        layout.addWidget(self.backup_table)
        import_btn.clicked.connect(self.start_import)
        pick_btn.clicked.connect(self.pick_and_import)
        export_btn.clicked.connect(self.export_all_styled)
        template_btn.clicked.connect(self.download_template)
        backup_btn.clicked.connect(self.make_backup)
        restore_selected_btn.clicked.connect(self.restore_selected_backup)
        self._register_page("io", page)

    def _settings_page(self) -> None:
        page = QWidget()
        layout = QVBoxLayout(page)
        layout.setContentsMargins(32, 32, 32, 32)
        layout.setSpacing(24)
        title = QLabel("Ayarlar")
        title.setObjectName("Title")
        layout.addWidget(title)
        note = QLabel("Bu bölmədəki əməliyyatlar PIN kodu tələb edir.")
        note.setObjectName("Muted")
        layout.addWidget(note)

        cards_row = QHBoxLayout()
        cards_row.setSpacing(20)

        def _make_action_card(header_text: str, desc_text: str, btn_label: str, btn_style: str, callback) -> QFrame:
            card = QFrame()
            card.setObjectName("Card")
            card.setMinimumWidth(260)
            cl = QVBoxLayout(card)
            cl.setContentsMargins(20, 20, 20, 20)
            cl.setSpacing(10)
            h = QLabel(header_text)
            h.setObjectName("Section")
            d = QLabel(desc_text)
            d.setObjectName("Muted")
            d.setWordWrap(True)
            btn = QPushButton(btn_label)
            btn.setStyleSheet(btn_style)
            btn.setMinimumHeight(40)
            cl.addWidget(h)
            cl.addWidget(d)
            cl.addStretch()
            cl.addWidget(btn)
            btn.clicked.connect(callback)
            return card

        backup_card = _make_action_card(
            "Backup yarat",
            "Mövcud bazanın ehtiyat nüsxəsini fayl sisteminə yazır.",
            "Backup yarat",
            "background:#0f766e;border-color:#0f766e;color:#ffffff;font-weight:700;border-radius:7px;padding:10px;",
            self._settings_backup,
        )
        restore_card = _make_action_card(
            "Backupu yüklə",
            "Əvvəlki backup faylını seçib bazanı bərpa edir. Mövcud data əvəzlənir.",
            "Backup faylı seç",
            "background:#2563eb;border-color:#2563eb;color:#ffffff;font-weight:700;border-radius:7px;padding:10px;",
            self._settings_restore,
        )
        pin_card = _make_action_card(
            "PIN dəyiş",
            "Təhlükəli əməliyyatlar üçün istifadə olunan PIN kodunu yeniləyir.",
            "PIN dəyiş",
            "background:#475569;border-color:#334155;color:#ffffff;font-weight:700;border-radius:7px;padding:10px;",
            self._settings_change_pin,
        )
        clear_card = _make_action_card(
            "Bütün dataları təmizlə",
            "Bütün müştəri, əməliyyat, məhsul və hesabat datalarını silir. Bu əməliyyat geri qaytarıla bilməz.",
            "Dataları təmizlə",
            "background:#dc2626;border-color:#b91c1c;color:#ffffff;font-weight:700;border-radius:7px;padding:10px;",
            self._settings_clear,
        )
        cards_row.addWidget(backup_card)
        cards_row.addWidget(restore_card)
        cards_row.addWidget(pin_card)
        cards_row.addWidget(clear_card)
        cards_row.addStretch()
        layout.addLayout(cards_row)
        layout.addStretch()
        self._register_page("settings", page)

    def _pin_ok(self) -> bool:
        pin, ok = QInputDialog.getText(self, "PIN tələb olunur", "PIN kodu daxil edin:", QLineEdit.Password)
        if not ok:
            return False
        if pin.strip() != self._current_pin():
            QMessageBox.warning(self, "Yanlış PIN", "Daxil edilən PIN yanlışdır.")
            return False
        return True

    def _current_pin(self) -> str:
        return str(SETTINGS.value("security/pin", "2099") or "2099")

    def _settings_change_pin(self) -> None:
        if not self._pin_ok():
            return
        new_pin, ok = QInputDialog.getText(self, "Yeni PIN", "Yeni PIN kodu daxil edin:", QLineEdit.Password)
        if not ok:
            return
        new_pin = new_pin.strip()
        if len(new_pin) < 4 or not new_pin.isdigit():
            QMessageBox.warning(self, "PIN", "PIN ən azı 4 rəqəmdən ibarət olmalıdır.")
            return
        confirm_pin, ok = QInputDialog.getText(self, "Yeni PIN", "Yeni PIN kodunu təkrar daxil edin:", QLineEdit.Password)
        if not ok:
            return
        if new_pin != confirm_pin.strip():
            QMessageBox.warning(self, "PIN", "PIN kodları uyğun gəlmir.")
            return
        SETTINGS.setValue("security/pin", new_pin)
        QMessageBox.information(self, "PIN", "PIN uğurla dəyişdirildi.")

    def _settings_backup(self) -> None:
        if not self._pin_ok():
            return
        path = backup_db(label="manual")
        if path:
            self.load_backups()
            QMessageBox.information(self, "Backup", f"Backup uğurla yaradıldı:\n{path}")
        else:
            QMessageBox.warning(self, "Backup", "Baza faylı hələ yaradılmayıb.")

    def _settings_restore(self) -> None:
        if not self._pin_ok():
            return
        file_path, _ = QFileDialog.getOpenFileName(self, "Backup faylı seç", str(DB_PATH.parent / "backups"), "SQLite DB (*.db)")
        if not file_path:
            return
        self._restore_backup_path(Path(file_path))

    def _restore_backup_path(self, backup_path: Path) -> None:
        if not backup_path.exists():
            QMessageBox.warning(self, "Backup", "Seçilmiş backup faylı tapılmadı.")
            return
        try:
            stat = backup_path.stat()
            size_mb = stat.st_size / (1024 * 1024)
            stamp = datetime.fromtimestamp(stat.st_mtime).strftime("%d.%m.%Y %H:%M:%S")
        except OSError:
            size_mb = 0
            stamp = "bilinmir"
        confirm = QMessageBox.question(
            self, "Bərpa et",
            f"Backup: {backup_path.name}\nTarix: {stamp}\nÖlçü: {size_mb:.2f} MB\n\nMövcud baza əvəzlənəcək. Davam edirsiniz?",
            QMessageBox.Yes | QMessageBox.No,
        )
        if confirm != QMessageBox.Yes:
            return
        self.con.close()
        restore_db_from_backup(backup_path)
        self.con = connect()
        init_db(self.con)
        self.selected_party_id = None
        self._undo_stack.clear()
        self.refresh_all()
        self.load_backups()
        self._mark_dirty("Backup bərpa edildi")
        QMessageBox.information(self, "Bərpa", "Backup uğurla yükləndi.")

    def restore_selected_backup(self) -> None:
        rows = sorted({item.row() for item in self.backup_table.selectedItems()}) if hasattr(self, "backup_table") else []
        if not rows:
            QMessageBox.warning(self, "Backup", "Əvvəl backup siyahısından bir sətr seçin.")
            return
        path_item = self.backup_table.item(rows[0], 3)
        if not path_item or not path_item.text().strip():
            QMessageBox.warning(self, "Backup", "Seçilən backup üçün fayl yolu yoxdur.")
            return
        if not self._pin_ok():
            return
        self._restore_backup_path(Path(path_item.text().strip()))

    def _settings_clear(self) -> None:
        if not self._pin_ok():
            return
        confirm = QMessageBox.question(
            self, "Dataları Təmizlə",
            "Bütün müştəri, əməliyyat, məhsul və hesabat dataları silinəcək.\nBu əməliyyat geri qaytarıla bilməz.\n\nDavam etmək istəyirsiniz?",
            QMessageBox.Yes | QMessageBox.No,
        )
        if confirm != QMessageBox.Yes:
            return
        backup_db(label="before_clear")
        clear_all_data(self.con, self.company_id)
        self.selected_party_id = None
        self._undo_stack.clear()
        self.refresh_all()
        self.load_backups()
        self._mark_dirty("Bütün data təmizləndi")
        QMessageBox.information(self, "Təmizləndi", "Bütün datalar silindi. Backup avtomatik yaradıldı.")

    def start_import(self) -> None:
        if not self._set_busy(True, "Import gedir"):
            return
        self.status_label.setText("Import gedir...")
        self.worker = ImportWorker(company_id=self.company_id)
        self.worker.finished_ok.connect(self.import_done)
        self.worker.failed.connect(self.import_failed)
        self.worker.start()

    def import_done(self, message: str) -> None:
        self._set_busy(False)
        self.status_label.setText(message)
        self.show_toast("Import tamamlandı", tone="success")
        if hasattr(self, "io_log"):
            self.io_log.setText(message)
        self.refresh_all()
        self.load_import_history()
        self.load_backups()
        self._mark_dirty("Import tamamlandı")

    def import_failed(self, message: str) -> None:
        self._set_busy(False)
        self.status_label.setText("Import xətası")
        self.load_import_history()
        self.load_backups()
        self.show_toast("Import xətası", tone="error")
        QMessageBox.critical(self, "Import xətası", message)

    def refresh_all(self) -> None:
        self.load_dashboard()
        self.load_parties()
        self.load_debt_customers()
        self.load_products()

    def load_dashboard(self) -> None:
        stats = dashboard_stats(self.con, self.company_id)
        period = self.dashboard_period.currentData() if hasattr(self, "dashboard_period") else "monthly"
        pstats = period_stats(self.con, period, self.company_id)
        self.card_parties.set_value(str(int(stats["party_count"])))
        self.card_entries.set_value(str(int(stats["entries"])))
        self.card_receivable.set_value(f"{stats['receivable']:,.2f}")
        self.card_payable.set_value(f"{stats['payable']:,.2f}", "#dc2626" if float(stats["payable"] or 0) > 0 else "#d97706")
        self.card_period_in.set_value(f"{pstats['amount_in']:,.2f}")
        self.card_period_out.set_value(f"{pstats['amount_out']:,.2f}")
        self.card_period_net.set_value(f"{pstats['net']:,.2f}", "#16a34a" if float(pstats["net"] or 0) >= 0 else "#dc2626")
        self.card_period_count.set_value(str(int(pstats["entries"])))
        series = chart_series(self.con, period, self.company_id)
        buckets = [str(row["bucket"]) for row in series]
        self.main_chart.set_series(
            [
                ("Çıxış", [float(row["amount_out"] or 0) for row in series], "#0f766e"),
                ("Giriş", [float(row["amount_in"] or 0) for row in series], "#1d4ed8"),
            ],
            buckets,
        )
        self._fill_top_table()
        self._fill_template_table()

    def _fill_top_table(self) -> None:
        rows = top_debtors(self.con, company_id=self.company_id)
        if not rows:
            self.top_table.setRowCount(1)
            item = QTableWidgetItem("Məlumat yoxdur")
            item.setForeground(QColor("#64748b"))
            item.setTextAlignment(Qt.AlignCenter)
            self.top_table.setItem(0, 0, item)
            self.top_table.setSpan(0, 0, 1, 4)
            return
        self.top_table.clearSpans()
        self.top_table.setRowCount(len(rows))
        for r, row in enumerate(rows):
            vals = [row["code"], row["name"], self._template_name(row["template_key"]), f"{row['total']:,.2f}"]
            for c, val in enumerate(vals):
                item = QTableWidgetItem(str(val))
                if c == 2:
                    item.setForeground(QColor(TEMPLATE_COLORS.get(row["template_key"], "#334155")))
                if c == 3:
                    total = float(row["total"] or 0)
                    item.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                    item.setForeground(QColor("#15803d" if total >= 0 else "#b45309"))
                    item.setBackground(QColor("#ecfdf5" if total >= 0 else "#fff7ed"))
                self.top_table.setItem(r, c, item)
        auto_size_new_table(self.top_table)

    def _fill_template_table(self) -> None:
        rows = template_breakdown(self.con, self.company_id)
        if not rows:
            self.template_table.setRowCount(1)
            item = QTableWidgetItem("Məlumat yoxdur")
            item.setForeground(QColor("#64748b"))
            item.setTextAlignment(Qt.AlignCenter)
            self.template_table.setItem(0, 0, item)
            self.template_table.setSpan(0, 0, 1, 3)
            return
        self.template_table.clearSpans()
        self.template_table.setRowCount(len(rows))
        for r, row in enumerate(rows):
            vals = [self._template_name(row["template_key"]), row["party_count"], f"{row['total']:,.2f}"]
            for c, val in enumerate(vals):
                item = QTableWidgetItem(str(val))
                if c == 0:
                    item.setForeground(QColor(TEMPLATE_COLORS.get(row["template_key"], "#334155")))
                if c in (1, 2):
                    item.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                if c == 2:
                    total = float(row["total"] or 0)
                    item.setForeground(QColor("#15803d" if total >= 0 else "#b45309"))
                    item.setBackground(QColor("#ecfdf5" if total >= 0 else "#fff7ed"))
                self.template_table.setItem(r, c, item)
        auto_size_new_table(self.template_table)

    def load_parties(self) -> None:
        self.party_editing_lock = True
        query = self.search.text() if hasattr(self, "search") else ""
        template_filter = self.template_filter.currentData() if hasattr(self, "template_filter") else ""
        debt_filter = self.debt_filter.currentData() if hasattr(self, "debt_filter") else "all"
        rows = [row for row in search_parties(self.con, query, limit=500, company_id=self.company_id) if not template_filter or row["template_key"] == template_filter]
        if debt_filter == "debt":
            rows = [row for row in rows if float(row["total"] or 0) > 0]
        elif debt_filter == "credit":
            rows = [row for row in rows if float(row["total"] or 0) < 0]
        elif debt_filter == "zero":
            rows = [row for row in rows if abs(float(row["total"] or 0)) < 0.0001]
        self.party_table.setRowCount(len(rows))
        for r, row in enumerate(rows):
            # col 0=ID, 1=Kod, 2=Bax(button), 3=Ad, 4=Şablon, 5=Yeni borc, 6=Köhnə borc, 7=Cəmi, 8=Son tarix
            vals = [
                row["id"],
                row["code"],
                "",  # button placeholder
                row["name"],
                self._template_name(row["template_key"]),
                f"{row['new_debt']:,.2f}",
                f"{row['old_debt']:,.2f}",
                f"{row['total']:,.2f}",
                format_date(row["last_entry_date"]),
            ]
            for c, val in enumerate(vals):
                item = QTableWidgetItem(str(val))
                if c in (5, 6, 7):
                    item.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                if c == 4:
                    item.setForeground(QColor(TEMPLATE_COLORS.get(row["template_key"], "#e7fffb")))
                if c not in PARTY_EDIT_COLUMNS:
                    item.setFlags(item.flags() & ~Qt.ItemIsEditable)
                self.party_table.setItem(r, c, item)
            party_id = int(row["id"])
            btn = QPushButton("Bax")
            btn.setStyleSheet(
                "background:#16a34a;border:1px solid #15803d;color:#ffffff;"
                "font-weight:700;padding:3px 10px;border-radius:5px;"
            )
            btn.setCursor(Qt.PointingHandCursor)
            btn.clicked.connect(lambda _=False, pid=party_id: self._open_party_from_list(pid))
            self.party_table.setCellWidget(r, 2, btn)
        self.party_table.setColumnWidth(2, 68)
        auto_size_new_table(self.party_table)
        self.party_editing_lock = False

    def party_cell_changed(self, item: QTableWidgetItem) -> None:
        if self._is_closing or self.party_editing_lock or item.column() not in PARTY_EDIT_COLUMNS:
            return
        if not self._ensure_connection():
            return
        id_item = self.party_table.item(item.row(), 0)
        if not id_item or not id_item.text():
            return
        try:
            update_party_cell(self.con, int(id_item.text()), PARTY_EDIT_COLUMNS[item.column()], item.text().strip())
        except Exception as exc:
            QMessageBox.warning(self, "Dəyişiklik alınmadı", str(exc))
            self.load_parties()
            return
        self.load_parties()
        self._pending_full_refresh = True
        self._mark_dirty("Müştəri məlumatı dəyişdi")
        self.show_toast("Müştəri yeniləndi", tone="success")

    def _set_customer_summary_cards(
        self,
        total_card: StatCard,
        in_card: StatCard,
        out_card: StatCard,
        count_card: StatCard,
        detail,
        status_label: QLabel | None = None,
    ) -> None:
        total = float(detail["total"] or 0)
        amount_in = float(detail["amount_in"] or 0)
        amount_out = float(detail["amount_out"] or 0)
        is_credit = amount_in >= amount_out
        total_color = "#16a34a" if is_credit else "#dc2626"
        total_card.set_value(f"{total:,.2f}", total_color)
        in_card.set_value(f"{amount_in:,.2f}", "#16a34a")
        out_card.set_value(f"{amount_out:,.2f}", "#dc2626")
        count_card.set_value(str(detail["entry_count"]), "#2563eb")
        if status_label is not None:
            if is_credit:
                status_label.setText("Status: Giriş çıxışdan çoxdur (yaşıl)")
                status_label.setStyleSheet("color:#15803d;font-weight:700;")
            else:
                status_label.setText("Status: Borcludur (çıxış girişdən çoxdur)")
                status_label.setStyleSheet("color:#dc2626;font-weight:700;")

    def load_debt_customers(self) -> None:
        if not hasattr(self, "debt_customer_table"):
            return
        query = self.debt_search.text() if hasattr(self, "debt_search") else ""
        rows = list(search_parties(self.con, query, limit=500, company_id=self.company_id))
        previous_party_id = self.current_debt_party_id
        self.debt_customer_table.setRowCount(len(rows))
        for r, row in enumerate(rows):
            vals = [
                row["id"],
                row["code"] or "",
                row["name"],
                f"{row['total']:,.2f}",
                format_date(row["last_entry_date"]),
            ]
            for c, val in enumerate(vals):
                item = QTableWidgetItem(str(val))
                if c == 3:
                    item.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                    total = float(row["total"] or 0)
                    item.setForeground(QColor("#dc2626" if total > 0 else "#16a34a" if total < 0 else "#64748b"))
                    item.setBackground(QColor("#fff1f2" if total > 0 else "#ecfdf5" if total < 0 else "#f8fafc"))
                self.debt_customer_table.setItem(r, c, item)
        auto_size_new_table(self.debt_customer_table)
        if rows:
            target_row = 0
            if previous_party_id is not None:
                for idx, row in enumerate(rows):
                    if int(row["id"]) == previous_party_id:
                        target_row = idx
                        break
            self.debt_customer_table.selectRow(target_row)
            self.load_debt_history_for_party(int(rows[target_row]["id"]))
        elif not rows:
            self.debt_history_table.setRowCount(0)
            self.debt_detail_table.setRowCount(0)
            self.current_debt_party_id = None
            self.debt_history_rows = []
            if hasattr(self, "debt_party_header"):
                self.debt_party_header.setText("Müştəri seçin")
            if hasattr(self, "debt_card_balance"):
                self.debt_card_balance.set_value("0.00", "#64748b")
                self.debt_card_in.set_value("0.00", "#16a34a")
                self.debt_card_out.set_value("0.00", "#dc2626")
                self.debt_card_count.set_value("0", "#2563eb")
            if hasattr(self, "debt_status"):
                self.debt_status.setText("Status: -")
                self.debt_status.setStyleSheet("color:#64748b;")
            self.debt_date_header.setText("Tarix seçin")
            self.debt_date_hint.setText("Seçilən tarix üzrə məhsul və ödəniş detalları burada görünəcək.")

    def load_selected_debt_history(self) -> None:
        if not hasattr(self, "debt_customer_table"):
            return
        items = self.debt_customer_table.selectedItems()
        if not items:
            return
        id_item = self.debt_customer_table.item(items[0].row(), 0)
        if not id_item or not id_item.text().strip():
            return
        self.load_debt_history_for_party(int(id_item.text()))

    def load_debt_history_for_party(self, party_id: int) -> None:
        self.current_debt_party_id = party_id
        detail = party_detail(self.con, party_id, self.company_id)
        if detail and hasattr(self, "debt_party_header"):
            tmpl = self._template_name(detail["template_key"])
            self.debt_party_header.setText(f"{detail['code']}  {detail['name']}  [{tmpl}]")
            self._set_customer_summary_cards(
                self.debt_card_balance,
                self.debt_card_in,
                self.debt_card_out,
                self.debt_card_count,
                detail,
                self.debt_status,
            )
        self.debt_history_rows = list(debt_increase_rows(self.con, party_id))
        self.render_debt_history()

    def _debt_filter_dates(self) -> tuple[date | None, date | None] | None:
        start_text = self.debt_date_from.text().strip() if hasattr(self, "debt_date_from") else ""
        end_text = self.debt_date_to.text().strip() if hasattr(self, "debt_date_to") else ""
        start_date = parse_filter_date(start_text) if start_text else None
        end_date = parse_filter_date(end_text) if end_text else None
        if start_text and start_date is None:
            QMessageBox.warning(self, "Tarix filteri", "Başlanğıc tarix düzgün deyil. Məs: 24.05.2026")
            return None
        if end_text and end_date is None:
            QMessageBox.warning(self, "Tarix filteri", "Son tarix düzgün deyil. Məs: 24.05.2026")
            return None
        if start_date and end_date and start_date > end_date:
            start_date, end_date = end_date, start_date
        return start_date, end_date

    def apply_debt_date_filter(self) -> None:
        if self.current_debt_party_id is None:
            QMessageBox.warning(self, "Tarix filteri", "Əvvəl müştəri seçin.")
            return
        self.render_debt_history()

    def clear_debt_date_filter(self) -> None:
        if hasattr(self, "debt_date_from"):
            self.debt_date_from.clear()
            self.debt_date_to.clear()
        self.render_debt_history()

    def render_debt_history(self) -> None:
        filter_dates = self._debt_filter_dates()
        if filter_dates is None:
            return
        start_date, end_date = filter_dates
        rows = []
        for row in self.debt_history_rows:
            row_date = parse_filter_date(row["debt_date"])
            if start_date and row_date and row_date < start_date:
                continue
            if end_date and row_date and row_date > end_date:
                continue
            rows.append(row)
        self.debt_history_table.blockSignals(True)
        self.debt_history_table.setRowCount(len(rows))
        for r, row in enumerate(rows):
            increase = float(row["increase"] or 0)
            products = str(row["products"] or "")
            if len(products) > 120:
                products = products[:117] + "..."
            if increase > 0.001:
                arrow = "▲"
                row_bg = QColor("#fff1f2")
                change_color = QColor("#b91c1c")
            elif increase < -0.001:
                arrow = "▼"
                row_bg = QColor("#ecfdf5")
                change_color = QColor("#15803d")
            else:
                arrow = "—"
                row_bg = QColor("#f8fafc")
                change_color = QColor("#64748b")
            vals = [
                format_date(row["debt_date"]),
                "",
                f"{arrow}  {increase:,.2f}",
                f"{float(row['amount_in'] or 0):,.2f}",
                f"{float(row['amount_out'] or 0):,.2f}",
                str(row["entry_count"]),
                products,
            ]
            for c, val in enumerate(vals):
                item = QTableWidgetItem(val)
                item.setBackground(row_bg)
                item.setToolTip(products)
                if c in (2, 3, 4, 5):
                    item.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                if c == 2:
                    item.setForeground(change_color)
                    font = item.font()
                    font.setBold(True)
                    item.setFont(font)
                if c == 3:
                    item.setForeground(QColor("#16a34a"))
                    item.setBackground(QColor("#ecfdf5"))
                if c == 4:
                    item.setForeground(QColor("#dc2626"))
                    item.setBackground(QColor("#fff1f2"))
                if c == 0:
                    font = item.font()
                    font.setBold(True)
                    item.setFont(font)
                self.debt_history_table.setItem(r, c, item)
            detail_btn = QPushButton("Bax")
            detail_btn.setObjectName("TableAction")
            detail_btn.setToolTip(products or "Bu tarix üzrə məhsullara bax")
            detail_btn.clicked.connect(lambda _checked=False, row_index=r: self.select_debt_history_row(row_index))
            self.debt_history_table.setCellWidget(r, 1, detail_btn)
        auto_size_new_table(self.debt_history_table)
        self.debt_history_table.horizontalHeader().setStretchLastSection(True)
        self._fit_debt_history_height()
        self.debt_history_table.blockSignals(False)
        if rows:
            self.debt_history_table.selectRow(0)
            self.load_selected_debt_date_details()
        else:
            self.debt_detail_table.setRowCount(0)
            self.debt_date_header.setText("Tarix seçin")
            self.debt_date_hint.setText("Bu filter üzrə borc hərəkəti yoxdur.")

    def _fit_debt_history_height(self) -> None:
        if not hasattr(self, "debt_history_table"):
            return
        row_count = self.debt_history_table.rowCount()
        header_h = self.debt_history_table.horizontalHeader().height()
        row_h = self.debt_history_table.verticalHeader().defaultSectionSize()
        frame = self.debt_history_table.frameWidth() * 2 + 12
        scrollbar_h = self.debt_history_table.horizontalScrollBar().sizeHint().height()
        desired = header_h + max(row_count, 1) * row_h + frame + scrollbar_h
        max_height = max(190, min(390, int(max(self.height(), 700) * 0.34)))
        final_height = max(150, min(desired, max_height))
        self.debt_history_table.setMinimumHeight(min(final_height, 190))
        self.debt_history_table.setMaximumHeight(final_height)
        if hasattr(self, "debt_history_split"):
            self.debt_history_split.setSizes([final_height, max(320, self.debt_history_split.height() - final_height)])

    def select_debt_history_row(self, row_index: int) -> None:
        if not hasattr(self, "debt_history_table"):
            return
        if row_index < 0 or row_index >= self.debt_history_table.rowCount():
            return
        self.debt_history_table.selectRow(row_index)
        self.load_selected_debt_date_details()

    def load_selected_debt_date_details(self) -> None:
        if not hasattr(self, "debt_detail_table"):
            return
        customer_items = self.debt_customer_table.selectedItems()
        history_items = self.debt_history_table.selectedItems()
        if not customer_items or not history_items:
            return
        party_item = self.debt_customer_table.item(customer_items[0].row(), 0)
        date_item = self.debt_history_table.item(history_items[0].row(), 0)
        if not party_item or not party_item.text().strip() or not date_item or not date_item.text().strip():
            return
        selected_date = parse_filter_date(date_item.text())
        if not selected_date:
            return
        rows = debt_entries_for_party_date(self.con, int(party_item.text()), selected_date.isoformat())
        total_in = sum(float(row["amount_in"] or 0) for row in rows)
        total_out = sum(float(row["amount_out"] or 0) for row in rows)
        self.debt_date_header.setText(f"{format_date(selected_date.isoformat())} üzrə əməliyyatlar")
        self.debt_date_hint.setText(
            f"{len(rows)} əməliyyat | Giriş: {total_in:,.2f} | Çıxış: {total_out:,.2f} | Net: {total_out - total_in:,.2f}"
        )
        self.debt_detail_table.setRowCount(len(rows))
        for r, row in enumerate(rows):
            vals = [
                row["id"],
                row["description"] or "",
                row["quantity_in"] or "",
                row["quantity_out"] or "",
                row["price"] or "",
                f"{float(row['amount_in'] or 0):,.2f}",
                f"{float(row['amount_out'] or 0):,.2f}",
                row["measure"] or "",
                row["serial_no"] or "",
                row["note"] or "",
            ]
            amount_in = float(row["amount_in"] or 0)
            amount_out = float(row["amount_out"] or 0)
            bg = QColor("#ffffff")
            if amount_in > 0:
                bg = QColor("#ecfdf5")
            if amount_out > 0:
                bg = QColor("#fff1f2")
            for c, val in enumerate(vals):
                item = QTableWidgetItem(str(val))
                item.setBackground(bg)
                if c in (2, 3, 4, 5, 6):
                    item.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                if c in (2, 5) and amount_in > 0:
                    item.setForeground(QColor("#16a34a"))
                if c in (3, 6) and amount_out > 0:
                    item.setForeground(QColor("#dc2626"))
                if c == 1:
                    font = item.font()
                    font.setBold(True)
                    item.setFont(font)
                self.debt_detail_table.setItem(r, c, item)
        auto_size_new_table(self.debt_detail_table)

    def export_selected_debt_date(self) -> None:
        if not hasattr(self, "debt_detail_table") or self.debt_detail_table.rowCount() == 0:
            QMessageBox.warning(self, "Export", "Export üçün əvvəl tarix seçin.")
            return
        title = self.debt_date_header.text().strip() or "Tarix detalları"
        headers = [
            self.debt_detail_table.horizontalHeaderItem(c).text()
            for c in range(1, self.debt_detail_table.columnCount())
            if not self.debt_detail_table.isColumnHidden(c)
        ]
        rows: list[list[str]] = []
        for r in range(self.debt_detail_table.rowCount()):
            row_data: list[str] = []
            for c in range(1, self.debt_detail_table.columnCount()):
                if self.debt_detail_table.isColumnHidden(c):
                    continue
                item = self.debt_detail_table.item(r, c)
                row_data.append(item.text() if item else "")
            if any(row_data):
                rows.append(row_data)
        if not rows:
            QMessageBox.warning(self, "Export", "Seçilən tarix üçün əməliyyat yoxdur.")
            return
        self._start_export_worker("report", "Tarix detalları export hazırlanır", headers=headers, rows=rows, label=title[:31])

    def _selected_debt_context(self) -> tuple[int, date, sqlite3.Row] | None:
        customer_items = self.debt_customer_table.selectedItems() if hasattr(self, "debt_customer_table") else []
        history_items = self.debt_history_table.selectedItems() if hasattr(self, "debt_history_table") else []
        if not customer_items:
            QMessageBox.warning(self, "Borc artımı", "Əvvəl müştəri seçin.")
            return None
        party_item = self.debt_customer_table.item(customer_items[0].row(), 0)
        if not party_item or not party_item.text().strip():
            QMessageBox.warning(self, "Borc artımı", "Seçilən müştəri tapılmadı.")
            return None
        party_id = int(party_item.text())
        detail = party_detail(self.con, party_id, self.company_id)
        if not detail:
            QMessageBox.warning(self, "Borc artımı", "Müştəri məlumatı tapılmadı.")
            return None
        if not history_items:
            QMessageBox.warning(self, "Borc artımı", "Əvvəl tarix sətrini seçin.")
            return None
        date_item = self.debt_history_table.item(history_items[0].row(), 0)
        selected_date = parse_filter_date(date_item.text() if date_item else "")
        if not selected_date:
            QMessageBox.warning(self, "Borc artımı", "Seçilən tarix oxunmadı.")
            return None
        return party_id, selected_date, detail

    def _debt_invoice_html(self, party_id: int, selected_date: date, detail: sqlite3.Row) -> str:
        rows = debt_entries_for_party_date(self.con, party_id, selected_date.isoformat())
        total_in = sum(float(row["amount_in"] or 0) for row in rows)
        total_out = sum(float(row["amount_out"] or 0) for row in rows)
        net = total_out - total_in
        body = []
        for idx, row in enumerate(rows, start=1):
            amount_in = float(row["amount_in"] or 0)
            amount_out = float(row["amount_out"] or 0)
            body.append(
                "<tr>"
                f"<td class='center'>{idx}</td>"
                f"<td>{escape(str(row['description'] or ''))}</td>"
                f"<td class='num in'>{float(row['quantity_in'] or 0):,.2f}</td>"
                f"<td class='num out'>{float(row['quantity_out'] or 0):,.2f}</td>"
                f"<td class='num'>{float(row['price'] or 0):,.2f}</td>"
                f"<td class='num in'>{amount_in:,.2f}</td>"
                f"<td class='num out'>{amount_out:,.2f}</td>"
                f"<td>{escape(str(row['measure'] or ''))}</td>"
                f"<td>{escape(str(row['serial_no'] or ''))}</td>"
                f"<td>{escape(str(row['note'] or ''))}</td>"
                "</tr>"
            )
        if not body:
            body.append("<tr><td colspan='10' class='empty'>Bu tarix üzrə əməliyyat yoxdur.</td></tr>")
        net_class = "out" if net > 0 else "in" if net < 0 else ""
        return f"""
        <html>
        <head>
        <style>
            @page {{ size: A4 landscape; margin: 8mm; }}
            * {{ box-sizing: border-box; }}
            body {{ font-family: Arial, sans-serif; color: #111827; margin: 0; font-size: 10.5pt; }}
            h1 {{ font-size: 26pt; margin: 0 0 3mm 0; }}
            h2 {{ font-size: 15pt; margin: 0; }}
            .muted {{ color: #64748b; }}
            .top {{ width: 100%; border-bottom: 2px solid #111827; padding-bottom: 5mm; margin-bottom: 5mm; }}
            .top td {{ border: 0; padding: 0; }}
            .brand {{ text-align: right; }}
            .box {{ border: 1px solid #cbd5e1; padding: 4mm; margin: 0 0 5mm 0; font-size: 11pt; }}
            table {{ width: 100%; border-collapse: collapse; table-layout: fixed; font-size: 9.5pt; }}
            th {{ background: #e5edf7; color: #1e293b; border: 1px solid #cbd5e1; padding: 2.2mm 1.5mm; }}
            td {{ border: 1px solid #d7e0ea; padding: 2mm 1.5mm; vertical-align: top; }}
            .w-no {{ width: 6%; }}
            .w-desc {{ width: 26%; }}
            .w-small {{ width: 9%; }}
            .w-amount {{ width: 12%; }}
            .w-note {{ width: 13%; }}
            .num {{ text-align: right; white-space: nowrap; }}
            .center {{ text-align: center; }}
            .in {{ color: #15803d; font-weight: 700; }}
            .out {{ color: #dc2626; font-weight: 700; }}
            .totals td {{ font-size: 10pt; font-weight: 800; background: #f8fafc; }}
            .empty {{ text-align: center; color: #64748b; padding: 6mm; }}
        </style>
        </head>
        <body>
            <table class="top">
                <tr>
                <td>
                    <h1>QAİMƏ</h1>
                    <div class="muted">Borc artımı üzrə seçilmiş tarix detalları</div>
                </td>
                <td class="brand">
                    <h2>E-Office Borc və Ticarət</h2>
                    <div class="muted">Çap tarixi: {format_date(date.today().isoformat())}</div>
                </td>
                </tr>
            </table>
            <div class="box">
                <b>Müştəri:</b> {escape(str(detail['code'] or ''))} {escape(str(detail['name'] or ''))}<br>
                <b>Tarix:</b> {format_date(selected_date.isoformat())}<br>
                <b>Cari balans:</b> <span class="{'out' if float(detail['total'] or 0) > 0 else 'in'}">{float(detail['total'] or 0):,.2f}</span>
            </div>
            <table>
                <tr>
                    <th class="w-no">№</th><th class="w-desc">Məhsul/Məzmun</th><th class="w-small">Giriş</th><th class="w-small">Çıxış</th><th class="w-small">Qiymət</th>
                    <th class="w-amount">Məbləğ giriş</th><th class="w-amount">Məbləğ çıxış</th><th class="w-small">Ölçü</th><th class="w-small">S/N</th><th class="w-note">Qeyd</th>
                </tr>
                {''.join(body)}
                <tr class="totals">
                    <td colspan="5" class="num">Cəmi</td>
                    <td class="num in">{total_in:,.2f}</td>
                    <td class="num out">{total_out:,.2f}</td>
                    <td colspan="3" class="num {net_class}">Net borc artımı: {net:,.2f}</td>
                </tr>
            </table>
        </body>
        </html>
        """

    def print_selected_debt_date(self) -> None:
        context = self._selected_debt_context()
        if not context:
            return
        party_id, selected_date, detail = context
        html = self._debt_invoice_html(party_id, selected_date, detail)
        title = f"Qaime_{detail['code'] or ''}_{detail['name']}_{selected_date.isoformat()}"
        print_html(self, html, title)

    def print_selected_debt_history(self) -> None:
        customer_items = self.debt_customer_table.selectedItems() if hasattr(self, "debt_customer_table") else []
        if not customer_items:
            QMessageBox.warning(self, "Borc artımı", "Əvvəl müştəri seçin.")
            return
        party_item = self.debt_customer_table.item(customer_items[0].row(), 0)
        if not party_item or not party_item.text().strip():
            return
        party_id = int(party_item.text())
        detail = party_detail(self.con, party_id, self.company_id)
        if not detail:
            return
        rows = debt_increase_rows(self.con, party_id)
        body = []
        for row in rows:
            amount_in = float(row["amount_in"] or 0)
            amount_out = float(row["amount_out"] or 0)
            net = float(row["increase"] or 0)
            body.append(
                "<tr>"
                f"<td>{format_date(row['debt_date'])}</td>"
                f"<td class='num in'>{amount_in:,.2f}</td>"
                f"<td class='num out'>{amount_out:,.2f}</td>"
                f"<td class='num {'out' if net > 0 else 'in' if net < 0 else ''}'>{net:,.2f}</td>"
                f"<td class='num'>{int(row['entry_count'] or 0)}</td>"
                f"<td>{escape(str(row['products'] or ''))}</td>"
                "</tr>"
            )
        if not body:
            body.append("<tr><td colspan='6' class='empty'>Borc hərəkəti yoxdur.</td></tr>")
        html = f"""
        <html><head><style>
            body {{ font-family: Arial, sans-serif; color: #111827; }}
            h1 {{ font-size: 22px; margin-bottom: 2px; }}
            .muted {{ color: #64748b; }}
            table {{ width: 100%; border-collapse: collapse; font-size: 11px; }}
            th {{ background: #e5edf7; border: 1px solid #cbd5e1; padding: 6px; }}
            td {{ border: 1px solid #d7e0ea; padding: 5px; }}
            .num {{ text-align: right; white-space: nowrap; }}
            .in {{ color: #15803d; font-weight: 700; }}
            .out {{ color: #dc2626; font-weight: 700; }}
            .empty {{ text-align: center; color: #64748b; padding: 16px; }}
        </style></head><body>
            <h1>Borc tarixçəsi</h1>
            <div class="muted">Çap tarixi: {format_date(date.today().isoformat())}</div>
            <p><b>Müştəri:</b> {escape(str(detail['code'] or ''))} {escape(str(detail['name'] or ''))}
            | <b>Cari balans:</b> {float(detail['total'] or 0):,.2f}</p>
            <table>
                <tr><th>Tarix</th><th>Giriş/ödəniş</th><th>Çıxış/borc</th><th>Net dəyişiklik</th><th>Əməliyyat</th><th>Qısa məzmun</th></tr>
                {''.join(body)}
            </table>
        </body></html>
        """
        print_html(self, html, f"Borc_tarixcesi_{detail['code'] or ''}_{detail['name']}")

    def open_debt_customer(self) -> None:
        items = self.debt_customer_table.selectedItems() if hasattr(self, "debt_customer_table") else []
        if not items:
            return
        id_item = self.debt_customer_table.item(items[0].row(), 0)
        if not id_item or not id_item.text().strip():
            return
        self.selected_party_id = int(id_item.text())
        self.load_selected_party_by_id(self.selected_party_id)
        self.show_page("customer_detail")

    def capture_selected_party(self) -> None:
        items = self.party_table.selectedItems()
        if not items:
            return
        party_id = int(self.party_table.item(items[0].row(), 0).text())
        self.selected_party_id = party_id

    def _audit_ledger_change(self, entry_id: int, field: str, old_value: str, new_value: str) -> None:
        if not self.selected_party_id:
            return
        entry = self.con.execute(
            "SELECT description, amount_in, amount_out FROM ledger_entries WHERE id=?", (entry_id,)
        ).fetchone()
        desc = str(entry["description"] or "").strip() if entry else ""

        def _fmt(v: str) -> str:
            try:
                return f"{float(v.replace(',', '').replace(' ', '')):,.2f}"
            except (ValueError, AttributeError):
                return v or "—"

        msg: str | None = None
        if field == "amount_out":
            try:
                val = float(new_value.replace(",", "").replace(" ", "") or 0)
            except ValueError:
                val = 0.0
            if val > 0:
                msg = f"Borc əlavə edildi: {_fmt(new_value)}" + (f" — {desc}" if desc else "")
            elif old_value:
                msg = f"Borc sıfırlandı" + (f" — {desc}" if desc else "")
        elif field == "amount_in":
            try:
                val = float(new_value.replace(",", "").replace(" ", "") or 0)
            except ValueError:
                val = 0.0
            if val > 0:
                msg = f"Ödəniş qeydə alındı: {_fmt(new_value)}" + (f" — {desc}" if desc else "")
        elif field == "description":
            if new_value:
                if old_value:
                    msg = f"Məhsul/xidmət dəyişdirildi: {old_value} → {new_value}"
                else:
                    msg = f"Məhsul/xidmət qeyd edildi: {new_value}"
        elif field == "entry_date" and old_value:
            msg = f"Tarix dəyişdirildi: {format_date(old_value)} → {format_date(new_value)}"
        elif new_value:
            _labels = {
                "price": "Qiymət", "quantity_in": "Giriş say", "quantity_out": "Çıxış say",
                "measure": "Ölçü", "serial_no": "S/N", "note": "Qeyd",
            }
            label = _labels.get(field, field)
            suffix = (f" — {desc}" if desc else "")
            if old_value:
                msg = f"{label} dəyişdirildi: {old_value} → {new_value}{suffix}"
            else:
                msg = f"{label} əlavə edildi: {new_value}{suffix}"

        if msg:
            add_audit_log(self.con, self.selected_party_id, msg)

    def _open_party_from_list(self, party_id: int) -> None:
        self.selected_party_id = party_id
        self.load_selected_party_by_id(party_id)
        self.show_page("customer_detail")

    def open_selected_party(self) -> None:
        if not self.selected_party_id:
            QMessageBox.warning(self, "Müştəri seçin", "Əvvəl siyahıdan müştəri seçilməlidir.")
            return
        self.load_selected_party_by_id(self.selected_party_id)
        self.show_page("customer_detail")

    def load_selected_party_by_id(self, party_id: int) -> None:
        self.selected_party_id = party_id
        if hasattr(self, "ledger_table"):
            self.ledger_table.setProperty("column_filters", {})
        detail = party_detail(self.con, party_id, self.company_id)
        if not detail:
            return
        template_key = detail["template_key"]
        self.party_title.setText(f"{detail['code']}  {detail['name']}")
        self.party_badge.setText(self._template_name(template_key))
        self.party_badge.setStyleSheet(f"background: {TEMPLATE_COLORS.get(template_key, '#155b69')}; color: #ffffff;")
        self._set_customer_summary_cards(
            self.party_total,
            self.party_in,
            self.party_out,
            self.party_entry_count,
            detail,
            self.party_status,
        )
        self._load_ledger(party_id)
        self._load_notes(party_id)
        self._load_daily_reports(party_id)

    def load_selected_party(self) -> None:
        items = self.party_table.selectedItems()
        if not items:
            return
        party_id = int(self.party_table.item(items[0].row(), 0).text())
        self.selected_party_id = party_id
        if not hasattr(self, "party_title"):
            return
        detail = party_detail(self.con, party_id, self.company_id)
        if not detail:
            return
        template_key = detail["template_key"]
        self.party_title.setText(f"{detail['code']}  {detail['name']}")
        self.party_badge.setText(self._template_name(template_key))
        self.party_badge.setStyleSheet(f"background: {TEMPLATE_COLORS.get(template_key, '#155b69')}; color: #061722;")
        self._set_customer_summary_cards(
            self.party_total,
            self.party_in,
            self.party_out,
            self.party_entry_count,
            detail,
            self.party_status,
        )
        self._load_ledger(party_id)
        self._load_notes(party_id)

    def _load_ledger(self, party_id: int) -> None:
        self.editing_lock = True
        rows = list(ledger_for_party(self.con, party_id))
        min_rows = max(len(rows) + 20, 20)
        self.ledger_table.setRowCount(min_rows)
        for r in range(min_rows):
            for c in range(self.ledger_table.columnCount()):
                item = QTableWidgetItem("")
                if c < 11 and c not in EDIT_COLUMNS:
                    item.setFlags(item.flags() & ~Qt.ItemIsEditable)
                item.setForeground(QColor("#0f172a"))
                item.setBackground(QColor("#ffffff"))
                self.ledger_table.setItem(r, c, item)
        for r, row in enumerate(rows):
            amount_in_val = float(row["amount_in"] or 0)
            amount_out_val = float(row["amount_out"] or 0)
            vals = [
                row["id"],
                format_date(row["entry_date"]),
                row["description"] or "",
                row["width"] or "",
                row["length"] or "",
                row["quantity_in"] or "",
                row["quantity_out"] or "",
                row["area"] or "",
                row["price"] or "",
                "" if abs(amount_in_val) < 0.0000001 else f"{amount_in_val:g}",
                "" if abs(amount_out_val) < 0.0000001 else f"{amount_out_val:g}",
                row["measure"] or "",
                row["serial_no"] or "",
                row["note"] or "",
            ]
            row_color = QColor("#ffffff")
            text_color = QColor("#0f172a")
            if float(row["amount_in"] or 0) > 0:
                row_color = QColor("#dcfce7")
            if float(row["amount_out"] or 0) > 0:
                row_color = QColor("#e0f2fe")
            for c, val in enumerate(vals):
                item = QTableWidgetItem(str(val))
                item.setBackground(row_color)
                item.setForeground(text_color)
                if c < 11 and c not in EDIT_COLUMNS:
                    item.setFlags(item.flags() & ~Qt.ItemIsEditable)
                self.ledger_table.setItem(r, c, item)
        auto_size_new_table(self.ledger_table)
        self.editing_lock = False

    def _load_notes(self, party_id: int) -> None:
        rows = party_notes(self.con, party_id)
        self.notes_table.setRowCount(len(rows))
        _type_labels = {
            "audit": "Audit",
            "manual": "Manual",
        }
        for r, row in enumerate(rows):
            source = str(row["source_sheet"] or "").lower()
            is_audit = source == "audit"
            type_label = _type_labels.get(source, row["source_sheet"] or "Import")
            date_str = format_date(row["note_date"] or row["created_at"])
            note_str = row["note"] or ""
            vals = [date_str, note_str, type_label, row["source_cell"] or ""]
            if is_audit:
                bg = QColor("#f0fdf4")
                fg_note = QColor("#15803d")
                fg_type = QColor("#16a34a")
            else:
                bg = QColor("#f0f9ff")
                fg_note = QColor("#1e40af")
                fg_type = QColor("#2563eb")
            for c, val in enumerate(vals):
                item = QTableWidgetItem(str(val))
                item.setBackground(bg)
                if c == 1:
                    item.setForeground(fg_note)
                    font = item.font()
                    font.setBold(is_audit)
                    item.setFont(font)
                elif c == 2:
                    item.setForeground(fg_type)
                self.notes_table.setItem(r, c, item)
        auto_size_new_table(self.notes_table)

    def _load_daily_reports(self, party_id: int) -> None:
        self.daily_report_editing_lock = True
        rows = daily_reports_for_party(self.con, party_id)
        self.daily_report_table.setRowCount(max(len(rows), 5))
        for r in range(self.daily_report_table.rowCount()):
            for c in range(6):
                item = QTableWidgetItem("")
                if c not in DAILY_REPORT_EDIT_COLUMNS:
                    item.setFlags(item.flags() & ~Qt.ItemIsEditable)
                self.daily_report_table.setItem(r, c, item)
        for r, row in enumerate(rows):
            vals = [
                format_date(row["report_date"]),
                f"{row['office_debt']:,.2f}",
                f"{row['region_debt']:,.2f}",
                f"{row['payment']:,.2f}",
                f"{row['balance']:,.2f}",
                row["balance_note"] or "",
            ]
            for c, val in enumerate(vals):
                item = QTableWidgetItem(str(val))
                if 1 <= c <= 4:
                    item.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                if c not in DAILY_REPORT_EDIT_COLUMNS:
                    item.setFlags(item.flags() & ~Qt.ItemIsEditable)
                self.daily_report_table.setItem(r, c, item)
        auto_size_new_table(self.daily_report_table)
        self.daily_report_editing_lock = False

    def daily_report_cell_changed(self, item: QTableWidgetItem) -> None:
        if self._is_closing or self.daily_report_editing_lock or item.column() not in DAILY_REPORT_EDIT_COLUMNS:
            return
        if not self._ensure_connection():
            return
        if not self.selected_party_id:
            return
        date_item = self.daily_report_table.item(item.row(), 0)
        if not date_item or not date_item.text().strip():
            return
        field = DAILY_REPORT_EDIT_COLUMNS[item.column()]
        old_rows = daily_reports_for_party(self.con, self.selected_party_id)
        old_row = next((row for row in old_rows if format_date(row["report_date"]) == date_item.text().strip()), None)
        old_value = ""
        if old_row:
            old_value = str(old_row[field] or "") if old_row[field] is not None else ""
            if field in {"region_debt", "payment"} and old_value:
                old_value = f"{float(old_value):,.2f}"
        try:
            update_daily_report_cell(self.con, self.selected_party_id, date_item.text().strip(), field, item.text().strip())
        except Exception as exc:
            self.daily_report_editing_lock = True
            item.setText(old_value)
            self.daily_report_editing_lock = False
            QMessageBox.warning(self, "Günlük hesabat", str(exc))
            return
        self._load_daily_reports(self.selected_party_id)
        self._refresh_after_ledger_edit()
        self._mark_dirty("Günlük hesabat dəyişdi")

    def add_customer_row(self) -> None:
        if not self.selected_party_id:
            return
        entry_id = create_empty_ledger_entry(self.con, self.selected_party_id)
        recompute_balances(self.con)
        self._load_ledger(self.selected_party_id)
        self._refresh_after_ledger_edit()
        self.focus_ledger_entry(entry_id, 2)
        self._mark_dirty("Yeni əməliyyat sətri əlavə edildi")

    def insert_customer_row_at(self, row: int) -> None:
        if not self.selected_party_id:
            return
        entry_id = create_empty_ledger_entry(self.con, self.selected_party_id)
        recompute_balances(self.con)
        self._load_ledger(self.selected_party_id)
        self._refresh_after_ledger_edit()
        self.focus_ledger_entry(entry_id, 2)
        self._mark_dirty("Yeni əməliyyat sətri əlavə edildi")

    def focus_ledger_entry(self, entry_id: int, column: int = 1) -> None:
        self.ledger_table.setProperty("column_filters", {})
        apply_table_filters(self.ledger_table)
        for row in range(self.ledger_table.rowCount()):
            id_item = self.ledger_table.item(row, 0)
            if id_item and id_item.text() == str(entry_id):
                self.ledger_table.setRowHidden(row, False)
                self.ledger_table.setCurrentCell(row, column)
                item = self.ledger_table.item(row, column)
                if item and item.flags() & Qt.ItemIsEditable:
                    self.ledger_table.editItem(item)
                break

    def add_customer_column(self) -> None:
        insert_extra_column(self.ledger_table, self.ledger_table.columnCount())

    def delete_selected_customer_rows(self) -> None:
        entry_ids: list[int] = []
        for item in self.ledger_table.selectedItems():
            id_item = self.ledger_table.item(item.row(), 0)
            if id_item and id_item.text().strip():
                entry_ids.append(int(id_item.text()))
        unique_ids = sorted(set(entry_ids))
        audit_msgs: list[str] = []
        for eid in unique_ids:
            e = self.con.execute(
                "SELECT description, amount_in, amount_out FROM ledger_entries WHERE id=?", (eid,)
            ).fetchone()
            if e:
                desc = str(e["description"] or "").strip() or "adsız əməliyyat"
                parts = []
                if float(e["amount_out"] or 0) > 0:
                    parts.append(f"borc: {float(e['amount_out']):,.2f}")
                if float(e["amount_in"] or 0) > 0:
                    parts.append(f"ödəniş: {float(e['amount_in']):,.2f}")
                detail = ", ".join(parts)
                audit_msgs.append(f"Əməliyyat silindi: {desc}" + (f" ({detail})" if detail else ""))
        delete_ledger_entries(self.con, unique_ids)
        if self.selected_party_id:
            for msg in audit_msgs:
                add_audit_log(self.con, self.selected_party_id, msg)
            self._load_ledger(self.selected_party_id)
        self._refresh_after_ledger_edit()
        if unique_ids:
            self._mark_dirty("Əməliyyat silindi")

    def delete_selected_customer_columns(self) -> None:
        cols = sorted({item.column() for item in self.ledger_table.selectedItems()}, reverse=True)
        for col in cols:
            if col >= 11:
                self.ledger_table.removeColumn(col)
            elif col in EDIT_COLUMNS:
                for row in range(self.ledger_table.rowCount()):
                    item = self.ledger_table.item(row, col)
                    if item and item.flags() & Qt.ItemIsEditable:
                        item.setText("")

    def ledger_cell_changed(self, item: QTableWidgetItem) -> None:
        if self._is_closing or self.editing_lock or item.column() not in EDIT_COLUMNS:
            return
        if not self._ensure_connection():
            return
        created_for_edit = False
        id_item = self.ledger_table.item(item.row(), 0)
        if not id_item or not id_item.text().strip():
            if not self.selected_party_id:
                return
            entry_id = create_empty_ledger_entry(self.con, self.selected_party_id)
            self.ledger_table.item(item.row(), 0).setText(str(entry_id))
            created_for_edit = True
        else:
            entry_id = int(id_item.text())
        field = EDIT_COLUMNS[item.column()]
        old_row = self.con.execute(f"SELECT {field} FROM ledger_entries WHERE id=?", (entry_id,)).fetchone()
        old_value = str(old_row[field] or "") if old_row and old_row[field] is not None else ""
        new_value = item.text().strip()
        try:
            update_ledger_cell(self.con, entry_id, field, new_value)
        except Exception as exc:
            self.editing_lock = True
            item.setText(old_value)
            if created_for_edit:
                self.ledger_table.item(item.row(), 0).setText("")
            self.editing_lock = False
            QMessageBox.warning(self, "Dəyişiklik alınmadı", str(exc))
            return
        if new_value == old_value:
            return

        self._undo_stack.append((entry_id, field, old_value))
        if len(self._undo_stack) > 50:
            self._undo_stack.pop(0)
        self._audit_ledger_change(entry_id, field, old_value, new_value)
        self._refresh_ledger_row_from_db(item.row(), entry_id)
        self._refresh_after_ledger_edit()
        self._mark_dirty("Əməliyyat dəyişdi")
        self._flash_table_row(self.ledger_table, item.row(), 700)
        self._log_event(f"Ledger dəyişdi: id={entry_id}, sahə={field}, köhnə='{old_value}', yeni='{new_value}'")

    def _auto_fit_number_font(self, item: QTableWidgetItem) -> None:
        text = item.text().strip()
        # Auto-shrink long numeric strings to prevent visual overflow in report cells.
        if not text:
            return
        compact = text.replace(",", "").replace(".", "").replace("-", "").replace(" ", "")
        if not compact.isdigit():
            return
        length = len(compact)
        font = item.font()
        base = max(font.pointSize(), 10)
        if length >= 11:
            font.setPointSize(max(8, base - 2))
        elif length >= 9:
            font.setPointSize(max(9, base - 1))
        item.setFont(font)

    def load_reports(self) -> None:
        if not hasattr(self, "report_tables"):
            return
        period_keys = list(PERIODS.values())
        for period in period_keys:
            table = self.report_tables[period]
            rows = report_rows(self.con, period, company_id=self.company_id)
            table.setRowCount(len(rows))
            for r, row in enumerate(rows):
                vals = [
                    row["code"],
                    row["name"],
                    self._template_name(row["template_key"]),
                    f"{row['amount_in']:,.2f}",
                    f"{row['amount_out']:,.2f}",
                    f"{row['net']:,.2f}",
                    f"{row['total']:,.2f}",
                ]
                for c, val in enumerate(vals):
                    item = QTableWidgetItem(str(val))
                    if c >= 3:
                        item.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                        self._auto_fit_number_font(item)
                    if c == 2:
                        item.setForeground(QColor(TEMPLATE_COLORS.get(row["template_key"], "#e7fffb")))
                    table.setItem(r, c, item)
            auto_size_new_table(table, force=True)

        overall_table = self.report_tables.get(OVERALL_REPORT_KEY)
        if overall_table:
            rows = overall_report_rows(self.con, company_id=self.company_id)
            overall_table.setRowCount(len(rows))
            for r, row in enumerate(rows):
                vals = [
                    row["code"],
                    row["name"],
                    self._template_name(row["template_key"]),
                    f"{float(row['total_in'] or 0):,.2f}",
                    f"{float(row['total_out'] or 0):,.2f}",
                    f"{float(row['office_debt'] or 0):,.2f}",
                    f"{float(row['region_debt'] or 0):,.2f}",
                    f"{float(row['payment'] or 0):,.2f}",
                    f"{float(row['balance'] or 0):,.2f}",
                    format_date(row["last_payment_date"]),
                    format_date(row["last_debt_date"]),
                    str(row["debt_tag"] or ""),
                    f"{float(row['total'] or 0):,.2f}",
                ]
                for c, val in enumerate(vals):
                    item = QTableWidgetItem(str(val))
                    if c in (3, 4, 5, 6, 7, 8, 12):
                        item.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                        self._auto_fit_number_font(item)
                    if c == 2:
                        item.setForeground(QColor(TEMPLATE_COLORS.get(row["template_key"], "#e7fffb")))
                    if c == 11:
                        tag = str(row["debt_tag"] or "")
                        if tag == "Yeni borc":
                            item.setForeground(QColor("#16a34a"))
                        elif tag == "Köhnə borc":
                            item.setForeground(QColor("#dc2626"))
                    overall_table.setItem(r, c, item)
            auto_size_new_table(overall_table, force=True)

    def load_products(self) -> None:
        if not hasattr(self, "product_table"):
            return
        self.product_editing_lock = True
        query = self.product_search.text() if hasattr(self, "product_search") else ""
        rows = search_products(self.con, query, company_id=self.company_id)
        self.product_table.setRowCount(max(len(rows) + 20, 20))
        for r in range(self.product_table.rowCount()):
            for c in range(10):
                item = QTableWidgetItem("")
                if c not in PRODUCT_EDIT_COLUMNS:
                    item.setFlags(item.flags() & ~Qt.ItemIsEditable)
                self.product_table.setItem(r, c, item)
        for r, row in enumerate(rows):
            vals = [
                row["id"],
                row["name"],
                row["category"] or "",
                row["unit"] or "",
                row["quantity"],
                row["last_price"],
                row["usage_count"] or 0,
                format_date(row["last_used"]),
                row["note"] or "",
                format_date(row["updated_at"]),
            ]
            for c, val in enumerate(vals):
                item = QTableWidgetItem(str(val))
                if c in (4, 5, 6):
                    item.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                if c not in PRODUCT_EDIT_COLUMNS:
                    item.setFlags(item.flags() & ~Qt.ItemIsEditable)
                self.product_table.setItem(r, c, item)
        auto_size_new_table(self.product_table)
        self.product_editing_lock = False
        if rows and not self.product_table.selectedItems():
            self.product_table.selectRow(0)
        elif not rows:
            self.product_history_label.setText("Məhsul yoxdur")
            self.product_history_hint.setText("Axtarışa uyğun məhsul tapılmadı.")
            self.product_history_table.setRowCount(0)

    def load_selected_product_history(self) -> None:
        if not hasattr(self, "product_history_table"):
            return
        items = self.product_table.selectedItems()
        if not items:
            return
        row = items[0].row()
        name_item = self.product_table.item(row, 1)
        if not name_item or not name_item.text().strip():
            return
        product_name = name_item.text().strip()
        rows = product_usage_rows(self.con, product_name, company_id=self.company_id)
        self.product_history_label.setText(f"{product_name} üzrə hərəkətlər")
        total_in = sum(float(item["amount_in"] or 0) for item in rows)
        total_out = sum(float(item["amount_out"] or 0) for item in rows)
        self.product_history_hint.setText(f"{len(rows)} əməliyyat | Giriş: {total_in:,.2f} | Çıxış: {total_out:,.2f}")
        self.product_history_table.setRowCount(max(len(rows), 1))
        for r in range(self.product_history_table.rowCount()):
            for c in range(9):
                self.product_history_table.setItem(r, c, QTableWidgetItem(""))
        for r, item in enumerate(rows):
            vals = [
                format_date(item["entry_date"]),
                item["code"] or "",
                item["party_name"] or "",
                item["quantity_in"] or "",
                item["quantity_out"] or "",
                item["price"] or "",
                f"{float(item['amount_in'] or 0):,.2f}",
                f"{float(item['amount_out'] or 0):,.2f}",
                item["note"] or "",
            ]
            for c, val in enumerate(vals):
                cell = QTableWidgetItem(str(val))
                if c >= 3 and c <= 7:
                    cell.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                self.product_history_table.setItem(r, c, cell)
        auto_size_new_table(self.product_history_table)

    def add_product_row(self) -> None:
        product_id = upsert_product(self.con, "Yeni məhsul", company_id=self.company_id)
        self.load_products()
        self._mark_dirty("Məhsul əlavə edildi")
        if product_id:
            for row in range(self.product_table.rowCount()):
                item = self.product_table.item(row, 0)
                if item and item.text() == str(product_id):
                    self.product_table.setCurrentCell(row, 1)
                    self.product_table.editItem(self.product_table.item(row, 1))
                    break

    def product_cell_changed(self, item: QTableWidgetItem) -> None:
        if self._is_closing or self.product_editing_lock or item.column() not in PRODUCT_EDIT_COLUMNS:
            return
        if not self._ensure_connection():
            return
        id_item = self.product_table.item(item.row(), 0)
        if not id_item or not id_item.text().strip():
            if item.column() == 1 and item.text().strip():
                upsert_product(self.con, item.text().strip(), company_id=self.company_id)
                self.load_products()
                self._mark_dirty("Məhsul əlavə edildi")
            return
        try:
            update_product_cell(self.con, int(id_item.text()), PRODUCT_EDIT_COLUMNS[item.column()], item.text().strip())
        except Exception as exc:
            QMessageBox.warning(self, "Dəyişiklik alınmadı", str(exc))
            self.load_products()
            return
        self._mark_dirty("Məhsul məlumatı dəyişdi")

    def delete_selected_parties(self) -> None:
        rows = sorted({item.row() for item in self.party_table.selectedItems()})
        if not rows:
            return
        party_ids: list[int] = []
        names: list[str] = []
        for r in rows:
            id_item = self.party_table.item(r, 0)
            name_item = self.party_table.item(r, 3)
            if id_item and id_item.text().strip():
                party_ids.append(int(id_item.text()))
                names.append(name_item.text() if name_item else "")
        if not party_ids:
            return
        preview = "\n".join(names[:5]) + ("\n..." if len(names) > 5 else "")
        confirm = QMessageBox.question(
            self, "Müştərini sil",
            f"{len(party_ids)} müştəri və onların bütün əməliyyatları silinəcək:\n{preview}\n\nDavam edirsiniz?",
            QMessageBox.Yes | QMessageBox.No,
        )
        if confirm != QMessageBox.Yes:
            return
        delete_parties(self.con, party_ids)
        if self.selected_party_id in party_ids:
            self.selected_party_id = None
        self.refresh_all()
        self._mark_dirty("Müştəri silindi")

    def delete_selected_products(self) -> None:
        rows = sorted({item.row() for item in self.product_table.selectedItems()})
        if not rows:
            return
        product_ids: list[int] = []
        names: list[str] = []
        for r in rows:
            id_item = self.product_table.item(r, 0)
            name_item = self.product_table.item(r, 1)
            if id_item and id_item.text().strip():
                product_ids.append(int(id_item.text()))
                names.append(name_item.text() if name_item else "")
        if not product_ids:
            return
        preview = "\n".join(names[:5]) + ("\n..." if len(names) > 5 else "")
        confirm = QMessageBox.question(
            self, "Məhsulu sil",
            f"{len(product_ids)} məhsul silinəcək:\n{preview}\n\nDavam edirsiniz?",
            QMessageBox.Yes | QMessageBox.No,
        )
        if confirm != QMessageBox.Yes:
            return
        delete_products(self.con, product_ids)
        self.load_products()
        self._mark_dirty("Məhsul silindi")

    def create_party_dialog(self) -> None:
        dialog = NewPartyDialog(self)
        if dialog.exec() != QDialog.Accepted:
            return
        data = dialog.values()
        if not data["name"]:
            QMessageBox.warning(self, "Ad lazımdır", "Müştəri/ofis adı boş ola bilməz.")
            return
        data["company_id"] = self.company_id
        party_id = create_party(self.con, **data)
        recompute_balances(self.con, self.company_id)
        self.refresh_all()
        self.selected_party_id = party_id
        self.load_selected_party_by_id(party_id)
        self.show_page("customer_detail")
        self._mark_dirty("Müştəri yaradıldı")
        QMessageBox.information(self, "Yaradıldı", "Müştəri yaradıldı və hesabatlara bağlandı.")

    def export_all(self) -> None:
        path = export_workbook(self.con, company_id=self.company_id)
        self.io_log.setText(f"Export hazırdır: {path}")
        QMessageBox.information(self, "Export", f"Excel export yaradıldı:\n{path}")

    def export_all_styled(self) -> None:
        dest, _ = QFileDialog.getSaveFileName(
            self, "Stilizə Excel export saxla", "eoffice_export.xlsx", "Excel (*.xlsx)"
        )
        if not dest:
            return
        self._start_export_worker("styled", "Stilizə export hazırlanır", dest=Path(dest))

    def download_template(self) -> None:
        dest, _ = QFileDialog.getSaveFileName(
            self, "Şablon faylını saxla", "Ofislər.xlsx", "Excel (*.xlsx)"
        )
        if not dest:
            return
        try:
            save_template(Path(dest))
            self.io_log.setText(f"Şablon saxlandı: {dest}")
            QMessageBox.information(self, "Şablon", f"Şablon faylı saxlandı:\n{dest}")
        except Exception as exc:
            QMessageBox.critical(self, "Xəta", str(exc))

    def export_selected_party(self) -> None:
        if not self.selected_party_id:
            QMessageBox.warning(self, "Müştəri seçin", "Əvvəl müştəri seçilməlidir.")
            return
        self._start_export_worker("plain", "Müştəri export hazırlanır", party_id=self.selected_party_id)

    def print_selected_customer(self) -> None:
        if not self.selected_party_id:
            QMessageBox.warning(self, "Müştəri seçin", "Əvvəl müştəri seçilməlidir.")
            return
        detail = party_detail(self.con, self.selected_party_id, self.company_id)
        if not detail:
            return
        entries = list(ledger_for_party(self.con, self.selected_party_id, limit=2000))
        rows = "".join(
            f"<tr><td>{format_date(e['entry_date'])}</td><td>{e['description'] or ''}</td><td>{e['quantity_in'] or ''}</td>"
            f"<td>{e['quantity_out'] or ''}</td><td>{e['price'] or ''}</td><td>{e['amount_in']:,.2f}</td><td>{e['amount_out']:,.2f}</td></tr>"
            for e in entries
        )
        html = (
            f"<h2>{detail['code']} {detail['name']}</h2>"
            f"<p>Çap tarixi: {format_date(date.today().isoformat())}</p>"
            f"<p>Cari balans: <b>{detail['total']:,.2f}</b> | Giriş: {detail['amount_in']:,.2f} | Çıxış: {detail['amount_out']:,.2f}</p>"
            "<table border='1' cellspacing='0' cellpadding='4'>"
            "<tr><th>Tarix</th><th>Məhsul</th><th>Giriş</th><th>Çıxış</th><th>Qiymət</th><th>Məbləğ giriş</th><th>Məbləğ çıxış</th></tr>"
            f"{rows}</table>"
        )
        print_html(self, html, f"{detail['code']} {detail['name']}")

    def print_customers(self) -> None:
        rows = list(search_parties(self.con, self.search.text() if hasattr(self, "search") else "", limit=1000, company_id=self.company_id))
        body = "".join(
            f"<tr><td>{row['code'] or ''}</td><td>{row['name']}</td><td>{self._template_name(row['template_key'])}</td>"
            f"<td>{row['new_debt']:,.2f}</td><td>{row['old_debt']:,.2f}</td><td>{row['total']:,.2f}</td></tr>"
            for row in rows
        )
        html = (
            "<h2>Müştərilərin hesabatı</h2>"
            f"<p>Çap tarixi: {format_date(date.today().isoformat())}</p>"
            "<table border='1' cellspacing='0' cellpadding='4'>"
            "<tr><th>Kod</th><th>Ad</th><th>Şablon</th><th>Yeni borc</th><th>Köhnə borc</th><th>Cəmi</th></tr>"
            f"{body}</table>"
        )
        print_html(self, html, "Musteriler")

    def make_backup(self) -> None:
        path = backup_db(label="manual")
        self.load_backups()
        self.show_toast("Backup yaradıldı" if path else "Backup alınmadı", tone="success" if path else "warn")
        QMessageBox.information(self, "Backup", f"Backup yaradıldı:\n{path}" if path else "DB hələ yaradılmayıb.")

    def _undo_handler(self) -> None:
        if not self._undo_stack:
            self.status_label.setText("Geri qayıtmaq üçün əməliyyat yoxdur")
            return
        entry_id, field, old_value = self._undo_stack.pop()
        try:
            update_ledger_cell(self.con, entry_id, field, old_value)
        except Exception:
            return
        if self.selected_party_id:
            self._load_ledger(self.selected_party_id)
        self._refresh_after_ledger_edit()
        self._mark_dirty("Dəyişiklik geri qaytarıldı")
        self.status_label.setText(f"Geri qaytarıldı: {field}")

    def _esc_handler(self) -> None:
        current = self.stack.currentIndex()
        if current == self.pages.get("customer_detail"):
            self.show_page("customers")

    def _ctrl_n_handler(self) -> None:
        if self.stack.currentIndex() == self.pages.get("customer_detail"):
            self.add_customer_row()

    def _ctrl_f_handler(self) -> None:
        self.show_page("customers")
        self.search.setFocus()
        self.search.selectAll()

    def _refresh_after_ledger_edit(self) -> None:
        if not self.selected_party_id:
            return
        detail = party_detail(self.con, self.selected_party_id, self.company_id)
        if not detail:
            return
        self._set_customer_summary_cards(
            self.party_total,
            self.party_in,
            self.party_out,
            self.party_entry_count,
            detail,
            self.party_status,
        )
        self.status_label.setText(f"Balans: {detail['total']:,.2f}")
        self._pending_full_refresh = True

    def _refresh_ledger_row_from_db(self, table_row: int, entry_id: int) -> None:
        row = self.con.execute(
            """
            SELECT id, entry_date, description, width, length, quantity_in, quantity_out,
                   area, price, amount_in, amount_out, measure, serial_no, note
            FROM ledger_entries
            WHERE id=?
            """,
            (entry_id,),
        ).fetchone()
        if not row:
            return
        amount_in_val = float(row["amount_in"] or 0)
        amount_out_val = float(row["amount_out"] or 0)
        vals = [
            row["id"],
            format_date(row["entry_date"]),
            row["description"] or "",
            row["width"] or "",
            row["length"] or "",
            row["quantity_in"] or "",
            row["quantity_out"] or "",
            row["area"] or "",
            row["price"] or "",
            "" if abs(amount_in_val) < 0.0000001 else f"{amount_in_val:g}",
            "" if abs(amount_out_val) < 0.0000001 else f"{amount_out_val:g}",
            row["measure"] or "",
            row["serial_no"] or "",
            row["note"] or "",
        ]
        self.editing_lock = True
        try:
            for c, val in enumerate(vals):
                item = self.ledger_table.item(table_row, c)
                if item is None:
                    item = QTableWidgetItem("")
                    self.ledger_table.setItem(table_row, c, item)
                item.setText(str(val))
        finally:
            self.editing_lock = False

    def _open_party_from_top_table(self, row: int, _col: int) -> None:
        code_item = self.top_table.item(row, 0)
        if not code_item or not code_item.text().strip():
            return
        code = code_item.text().strip()
        result = self.con.execute("SELECT id FROM parties WHERE code=?", (code,)).fetchone()
        if result:
            self.selected_party_id = int(result["id"])
            self.load_selected_party_by_id(self.selected_party_id)
            self.show_page("customer_detail")

    def _open_party_from_report_row(self, row: int, _col: int) -> None:
        keys = list(PERIODS.values()) + [OVERALL_REPORT_KEY]
        idx = self.report_tabs.currentIndex()
        if idx < 0 or idx >= len(keys):
            return
        table = self.report_tables.get(keys[idx])
        if not table:
            return
        code_item = table.item(row, 0)
        name_item = table.item(row, 1)
        if not code_item:
            return
        result = self.con.execute("SELECT id FROM parties WHERE code=?", (code_item.text().strip(),)).fetchone()
        if not result and name_item:
            result = self.con.execute("SELECT id FROM parties WHERE lower(name)=lower(?)", (name_item.text().strip(),)).fetchone()
        if result:
            self.selected_party_id = int(result["id"])
            self.load_selected_party_by_id(self.selected_party_id)
            self.show_page("customer_detail")

    def print_current_report_tab(self) -> None:
        period_keys = list(PERIODS.values()) + [OVERALL_REPORT_KEY]
        period_labels = list(PERIODS.keys()) + ["Ümumi hesabat"]
        idx = self.report_tabs.currentIndex()
        if idx < 0 or idx >= len(period_keys):
            return
        key = period_keys[idx]
        label = period_labels[idx]
        table = self.report_tables[key]

        rows_html = ""
        for r in range(table.rowCount()):
            if table.isRowHidden(r):
                continue
            cells = "".join(
                f"<td>{escape(table.item(r, c).text()) if table.item(r, c) else ''}</td>"
                for c in range(table.columnCount())
            )
            rows_html += f"<tr>{cells}</tr>"

        headers = "".join(
            f"<th>{escape(table.horizontalHeaderItem(c).text()) if table.horizontalHeaderItem(c) else ''}</th>"
            for c in range(table.columnCount())
        )

        css = (
            "<style>"
            "body{font-family:'Segoe UI','Noto Sans',Arial,sans-serif;color:#111;font-size:10pt;}"
            "h2{margin:0 0 8px 0;font-size:14pt;}"
            "p{margin:0 0 10px 0;color:#444;}"
            "table{width:100%;border-collapse:collapse;table-layout:fixed;}"
            "th,td{border:1px solid #bfc5d2;padding:4px 6px;word-wrap:break-word;overflow-wrap:anywhere;white-space:normal;}"
            "th{background:#eef2ff;font-weight:700;text-align:left;}"
            "tr:nth-child(even) td{background:#f8fafc;}"
            "</style>"
        )
        html = (
            f"{css}"
            f"<h2>Hesabat — {escape(label)}</h2>"
            f"<p>Çap tarixi: {format_date(date.today().isoformat())}</p>"
            f"<table><thead><tr>{headers}</tr></thead><tbody>{rows_html}</tbody></table>"
        )
        print_html(self, html, f"Hesabat_{label}")

    def export_current_report_tab(self) -> None:
        period_keys = list(PERIODS.values()) + [OVERALL_REPORT_KEY]
        period_labels = list(PERIODS.keys()) + ["Ümumi hesabat"]
        idx = self.report_tabs.currentIndex()
        if idx < 0 or idx >= len(period_keys):
            return
        key = period_keys[idx]
        label = period_labels[idx]
        table = self.report_tables[key]
        headers = [table.horizontalHeaderItem(c).text() if table.horizontalHeaderItem(c) else f"Col{c}" for c in range(table.columnCount())]
        rows = []
        for r in range(table.rowCount()):
            if table.isRowHidden(r):
                continue
            row_data = [table.item(r, c).text() if table.item(r, c) else "" for c in range(table.columnCount())]
            if any(row_data):
                rows.append(row_data)
        self._start_export_worker("report", "Hesabat export hazırlanır", headers=headers, rows=rows, label=label)

    def pick_and_import(self) -> None:
        path, _ = QFileDialog.getOpenFileName(self, "Excel faylı seç", "", "Excel faylları (*.xlsx *.xls)")
        if not path:
            return
        if not self._set_busy(True, "Import gedir"):
            return
        self.status_label.setText("Import gedir...")
        self.worker = ImportWorker(Path(path), company_id=self.company_id)
        self.worker.finished_ok.connect(self.import_done)
        self.worker.failed.connect(self.import_failed)
        self.worker.start()

    def _start_export_worker(
        self,
        kind: str,
        message: str,
        dest: Path | None = None,
        party_id: int | None = None,
        headers: list[str] | None = None,
        rows: list[list[str]] | None = None,
        label: str = "Hesabat",
    ) -> None:
        if not self._set_busy(True, message):
            return
        self.export_worker = ExportWorker(kind, dest=dest, party_id=party_id, company_id=self.company_id, headers=headers, rows=rows, label=label)
        self.export_worker.finished_ok.connect(self.export_done)
        self.export_worker.failed.connect(self.export_failed)
        self.export_worker.start()

    def export_done(self, path: str, kind: str) -> None:
        self._set_busy(False)
        if hasattr(self, "io_log"):
            self.io_log.setText(f"Export hazırdır: {path}")
        self.show_toast("Export hazırdır", tone="success")
        QMessageBox.information(self, "Export", f"Export yaradıldı:\n{path}")

    def export_failed(self, message: str) -> None:
        self._set_busy(False)
        self.show_toast("Export xətası", tone="error")
        QMessageBox.critical(self, "Export xətası", message)

    def load_import_history(self) -> None:
        if not hasattr(self, "import_history_table"):
            return
        rows = self.con.execute(
            "SELECT file_name, imported_at, status, rows_imported, error FROM import_batches ORDER BY id DESC LIMIT 100"
        ).fetchall()
        self.import_history_table.setRowCount(max(len(rows), 1))
        for r, row in enumerate(rows):
            vals = [
                row["file_name"],
                format_date(row["imported_at"]),
                row["status"],
                str(row["rows_imported"]),
                row["error"] or "",
            ]
            for c, val in enumerate(vals):
                self.import_history_table.setItem(r, c, QTableWidgetItem(str(val)))
        auto_size_new_table(self.import_history_table)

    def load_backups(self) -> None:
        if not hasattr(self, "backup_table"):
            return
        rows = list_backups()
        self.backup_table.setRowCount(max(len(rows), 1))
        for r in range(self.backup_table.rowCount()):
            for c in range(4):
                self.backup_table.setItem(r, c, QTableWidgetItem(""))
        for r, backup in enumerate(rows):
            size_mb = backup.size_bytes / (1024 * 1024)
            vals = [
                backup.created_at.strftime("%d.%m.%Y %H:%M:%S"),
                backup.name,
                f"{size_mb:.2f} MB",
                str(backup.path),
            ]
            for c, val in enumerate(vals):
                self.backup_table.setItem(r, c, QTableWidgetItem(val))
        auto_size_new_table(self.backup_table)

    def _template_name(self, key: str) -> str:
        return TEMPLATES.get(normalize_template_key(key), TEMPLATES["sale"]).name

    def product_names(self) -> list[str]:
        names: list[str] = []
        seen: set[str] = set()
        for row in search_products(self.con, "", limit=1000, company_id=self.company_id):
            name = str(row["name"] or "").strip()
            key = name.casefold()
            if name and key not in seen:
                names.append(name)
                seen.add(key)
        for row in self.con.execute(
            """
            SELECT DISTINCT description
            FROM ledger_entries
            WHERE description IS NOT NULL AND trim(description) != ''
            ORDER BY description
            LIMIT 3000
            """
        ):
            name = str(row["description"] or "").strip()
            key = name.casefold()
            if name and key not in seen:
                names.append(name)
                seen.add(key)
        return names


def run() -> None:
    app = QApplication(sys.argv)
    window = MainWindow()
    window.show()
    sys.exit(app.exec())


def print_html(parent: QWidget, html: str, title: str = "E-Office") -> None:
    printer = QPrinter(QPrinter.HighResolution)
    printer.setDocName(title)
    printer.setPageOrientation(QPageLayout.Landscape)
    printer.setPageMargins(QMarginsF(8, 8, 8, 8), QPageLayout.Millimeter)
    output_dir = runtime_subdir("exports")
    stamp = datetime.now().strftime("%d.%m.%Y_%H-%M")
    safe_title = re.sub(r"[^\w\- .#()]+", "_", title, flags=re.UNICODE).strip() or "E-Office"
    printer.setOutputFileName(str((output_dir / f"{safe_title}_{stamp}.pdf").resolve()))
    dialog = QPrintDialog(printer, parent)
    if dialog.exec() != QDialog.Accepted:
        return
    document = QTextDocument()
    document.setDocumentMargin(0)
    document.setPageSize(printer.pageRect(QPrinter.Point).size())
    document.setHtml(html)
    document.print_(printer)


def format_date(value) -> str:
    if value in (None, ""):
        return ""
    text = str(value).strip()
    for fmt in ("%Y-%m-%dT%H:%M:%S", "%Y-%m-%d %H:%M:%S", "%Y-%m-%d", "%d.%m.%Y", "%d.%m.%y"):
        try:
            return datetime.strptime(text[:19] if "T" in text or " " in text else text, fmt).strftime("%d.%m.%Y")
        except ValueError:
            continue
    return text


def parse_filter_date(value: str) -> date | None:
    text = value.strip()
    if not text:
        return None
    for fmt in ("%d.%m.%Y", "%d.%m.%y", "%Y-%m-%d", "%Y-%m-%dT%H:%M:%S"):
        try:
            return datetime.strptime(text[:19] if "T" in text else text, fmt).date()
        except ValueError:
            continue
    return None


def parse_filter_number(value: str) -> float | None:
    text = value.strip().replace(" ", "")
    if not text:
        return None
    if "," in text and "." in text:
        text = text.replace(",", "")
    elif "," in text:
        text = text.replace(",", ".")
    try:
        return float(text)
    except ValueError:
        return None


def filter_kind_for_column(table: QTableWidget, section: int) -> str:
    header = table.horizontalHeaderItem(section)
    title = (header.text() if header else "").lower()
    if "tarix" in title or "yenilənib" in title:
        return "date"
    values = []
    for row in range(table.rowCount()):
        item = table.item(row, section)
        if item and item.text().strip():
            values.append(item.text().strip())
        if len(values) >= 12:
            break
    if values and all(parse_filter_number(value) is not None for value in values):
        return "number"
    if values and all(parse_filter_date(value) is not None for value in values):
        return "date"
    return "text"


def filter_matches(text: str, rule: dict[str, str]) -> bool:
    kind = rule.get("kind", "text")
    op = rule.get("op", "contains")
    value = rule.get("value", "")
    value2 = rule.get("value2", "")
    if op == "empty":
        return not text.strip()
    if op == "not_empty":
        return bool(text.strip())
    if not value:
        return True
    if kind == "number":
        current = parse_filter_number(text)
        first = parse_filter_number(value)
        second = parse_filter_number(value2)
        if current is None or first is None:
            return False
        if op == "gt":
            return current > first
        if op == "lt":
            return current < first
        if op == "between":
            return second is not None and min(first, second) <= current <= max(first, second)
        return current == first
    if kind == "date":
        current = parse_filter_date(text)
        first = parse_filter_date(value)
        second = parse_filter_date(value2)
        if current is None or first is None:
            return False
        if op == "gt":
            return current > first
        if op == "lt":
            return current < first
        if op == "between":
            return second is not None and min(first, second) <= current <= max(first, second)
        return current == first
    current_text = text.casefold()
    needle = value.casefold()
    if op == "eq":
        return current_text == needle
    if op == "starts":
        return current_text.startswith(needle)
    if op == "not_contains":
        return needle not in current_text
    return needle in current_text


def _filter_summary(rule: dict[str, str]) -> str:
    labels = {
        "contains": "daxilində var",
        "not_contains": "daxilində yoxdur",
        "eq": "bərabərdir",
        "starts": "başlayır",
        "gt": "böyükdür",
        "lt": "kiçikdir",
        "between": "aralıq",
        "empty": "boşdur",
        "not_empty": "boş deyil",
    }
    op = rule.get("op", "")
    value = rule.get("value", "")
    value2 = rule.get("value2", "")
    if op == "between":
        return f"{labels.get(op, op)}: {value} - {value2}"
    if op in {"empty", "not_empty"}:
        return labels.get(op, op)
    return f"{labels.get(op, op)}: {value}"


def update_filter_headers(table: QTableWidget) -> None:
    filters = table.property("column_filters") or {}
    base_titles = table.property("base_header_titles")
    if not isinstance(base_titles, dict):
        base_titles = {}
    for section in range(table.columnCount()):
        header = table.horizontalHeaderItem(section)
        if not header:
            continue
        current = header.text().replace(" [filter]", "")
        base = base_titles.get(section, current)
        base_titles[section] = base
        if section in filters:
            header.setText(f"{base} [filter]")
            header.setToolTip(f"Filter aktivdir: {_filter_summary(filters[section])}")
            header.setForeground(QBrush(QColor("#2563eb")))
        else:
            header.setText(base)
            header.setToolTip("")
            header.setForeground(QBrush(QColor("#334155")))
    table.setProperty("base_header_titles", base_titles)


def apply_table_filters(table: QTableWidget) -> None:
    filters = table.property("column_filters") or {}
    for row in range(table.rowCount()):
        visible = True
        for section, rule in filters.items():
            item = table.item(row, int(section))
            text = item.text().strip() if item else ""
            if not filter_matches(text, rule):
                visible = False
                break
        table.setRowHidden(row, not visible)
    update_filter_headers(table)


def show_column_filter(table: QTableWidget, section: int) -> None:
    if table.isColumnHidden(section):
        return
    header = table.horizontalHeaderItem(section)
    title = header.text() if header else f"Sütun {section + 1}"
    kind = filter_kind_for_column(table, section)
    dialog = ColumnFilterDialog(table, section, kind, title)
    filters = dict(table.property("column_filters") or {})
    existing = filters.get(section)
    if existing:
        idx = dialog.operator.findData(existing.get("op"))
        if idx >= 0:
            dialog.operator.setCurrentIndex(idx)
        dialog.value.setText(existing.get("value", ""))
        dialog.value2.setText(existing.get("value2", ""))
    if dialog.exec() != QDialog.Accepted:
        return
    if dialog.cleared:
        filters.pop(section, None)
    else:
        data = dialog.filter_data()
        if data["value"]:
            filters[section] = data
        else:
            filters.pop(section, None)
    table.setProperty("column_filters", filters)
    apply_table_filters(table)


def enable_column_autofit(table: QTableWidget, key: str) -> None:
    if table.property("column_widths_key") == key:
        return

    if not table.property("spreadsheet_delegate_enabled"):
        table.setItemDelegate(SpreadsheetDelegate(table))
        table.setProperty("spreadsheet_delegate_enabled", True)

    table.setHorizontalScrollMode(QAbstractItemView.ScrollPerPixel)
    table.setWordWrap(False)
    table.setTextElideMode(Qt.ElideNone)

    header = table.horizontalHeader()
    header.setSectionResizeMode(QHeaderView.Interactive)
    header.setStretchLastSection(False)
    header.setMinimumSectionSize(55)
    header.setSectionsMovable(True)
    header.setDragEnabled(True)
    header.setDragDropMode(QAbstractItemView.InternalMove)

    settings_key = f"tables/{key}/widths"
    order_key = f"tables/{key}/order"
    saved = str(SETTINGS.value(settings_key, "") or "")
    restored = False
    if saved:
        widths = [int(part) for part in saved.split(",") if part.isdigit()]
        for section, width in enumerate(widths[: table.columnCount()]):
            if width > 0:
                table.setColumnWidth(section, width)
                restored = True

    saved_order = str(SETTINGS.value(order_key, "") or "")
    if saved_order:
        order = [int(part) for part in saved_order.split(",") if part.isdigit()]
        if sorted(order) == list(range(table.columnCount())):
            header.blockSignals(True)
            try:
                for visual_index, logical_index in enumerate(order):
                    current_visual = header.visualIndex(logical_index)
                    if current_visual >= 0 and current_visual != visual_index:
                        header.moveSection(current_visual, visual_index)
            finally:
                header.blockSignals(False)

    table.setProperty("column_widths_key", key)
    table.setProperty("needs_initial_autofit", not restored)

    def save_widths() -> None:
        widths = [str(table.columnWidth(section)) for section in range(table.columnCount())]
        SETTINGS.setValue(settings_key, ",".join(widths))

    def save_order() -> None:
        order = [str(header.logicalIndex(visual_index)) for visual_index in range(header.count())]
        SETTINGS.setValue(order_key, ",".join(order))

    def fit_section(section: int) -> None:
        table.resizeColumnToContents(section)
        save_widths()

    header.sectionResized.connect(lambda _section, _old, _new: save_widths())
    header.sectionMoved.connect(lambda _logical, _old_visual, _new_visual: save_order())
    if hasattr(header, "sectionHandleDoubleClicked"):
        header.sectionHandleDoubleClicked.connect(fit_section)


def auto_size_new_table(table: QTableWidget, force: bool = False) -> None:
    if table.property("dashboard_stretch_table"):
        apply_table_filters(table)
        return
    if not force and not table.property("needs_initial_autofit"):
        apply_table_filters(table)
        return
    for section in range(table.columnCount()):
        if not table.isColumnHidden(section):
            table.resizeColumnToContents(section)
            table.setColumnWidth(section, max(table.columnWidth(section), 72))
    table.setProperty("needs_initial_autofit", False)
    apply_table_filters(table)


def enable_header_insert_controls(table: QTableWidget) -> None:
    if table.property("header_insert_controls_enabled"):
        return
    table.setProperty("header_insert_controls_enabled", True)
    table.setProperty("core_columns", 11)
    table._header_insert_controller = HeaderInsertController(table, table)


def insert_blank_ledger_row(table: QTableWidget, row: int) -> None:
    row = max(0, min(row, table.rowCount()))
    selected_date = ""
    current = table.currentRow()
    if current >= 0:
        date_item = table.item(current, 1)
        selected_date = date_item.text() if date_item else ""
    old_block = table.blockSignals(True)
    table.insertRow(row)
    for col in range(table.columnCount()):
        item = QTableWidgetItem("")
        if col == 1 and selected_date:
            item.setText(selected_date)
        if col < int(table.property("core_columns") or 11) and col not in EDIT_COLUMNS:
            item.setFlags(item.flags() & ~Qt.ItemIsEditable)
        item.setForeground(QColor("#0f172a"))
        item.setBackground(QColor("#ffffff"))
        table.setItem(row, col, item)
    table.blockSignals(old_block)
    table.setCurrentCell(row, 1)


def insert_extra_column(table: QTableWidget, section: int) -> None:
    core_columns = int(table.property("core_columns") or 11)
    section = max(core_columns, min(section, table.columnCount()))
    old_block = table.blockSignals(True)
    table.insertColumn(section)
    table.setHorizontalHeaderItem(section, QTableWidgetItem(f"Boş {max(1, section - core_columns + 1)}"))
    for row in range(table.rowCount()):
        item = QTableWidgetItem("")
        item.setForeground(QColor("#0f172a"))
        item.setBackground(QColor("#ffffff"))
        table.setItem(row, section, item)
    table.blockSignals(old_block)
    table.setCurrentCell(table.currentRow() if table.currentRow() >= 0 else 0, section)
    enable_column_autofit(table, str(table.property("column_widths_key") or "ledger"))


def enable_table_context_menu(table: QTableWidget, add_cb, delete_cb) -> None:
    table.setContextMenuPolicy(Qt.CustomContextMenu)

    def _show(pos: QPoint) -> None:
        popup = QFrame(table.window(), Qt.Popup | Qt.FramelessWindowHint)
        popup.setStyleSheet(
            "QFrame{background:#ffffff;border:1px solid #d9e3ee;border-radius:9px;padding:4px;}"
        )
        lay = QVBoxLayout(popup)
        lay.setContentsMargins(6, 6, 6, 6)
        lay.setSpacing(5)
        add_btn = QPushButton("Əlavə et  +")
        add_btn.setStyleSheet(
            "background:#f59e0b;border:1px solid #d97706;color:#ffffff;font-weight:700;"
            "padding:9px 22px;border-radius:6px;text-align:center;"
        )
        del_btn = QPushButton("Sil")
        del_btn.setStyleSheet(
            "background:#dc2626;border:1px solid #b91c1c;color:#ffffff;font-weight:700;"
            "padding:9px 22px;border-radius:6px;text-align:center;"
        )
        lay.addWidget(add_btn)
        lay.addWidget(del_btn)
        popup.adjustSize()
        popup.move(table.viewport().mapToGlobal(pos))
        popup.show()
        add_btn.clicked.connect(lambda: (popup.close(), add_cb()))
        del_btn.clicked.connect(lambda: (popup.close(), delete_cb()))

    table.customContextMenuRequested.connect(_show)


def enable_header_rename(table: QTableWidget) -> None:
    pending: list[int | None] = [None]
    timer = QTimer()
    timer.setSingleShot(True)
    timer.setInterval(260)

    def on_single_click(section: int) -> None:
        pending[0] = section
        timer.start()

    def on_double_click(section: int) -> None:
        timer.stop()
        pending[0] = None
        show_column_filter(table, section)

    def on_timer() -> None:
        section = pending[0]
        pending[0] = None
        if section is None:
            return
        current = table.horizontalHeaderItem(section).text() if table.horizontalHeaderItem(section) else ""
        current = current.replace(" [filter]", "")
        text, ok = QInputDialog.getText(table, "Sütun adı", "Yeni sütun adı:", text=current)
        if ok and text.strip():
            table.setHorizontalHeaderItem(section, QTableWidgetItem(text.strip()))
            base_titles = dict(table.property("base_header_titles") or {})
            base_titles[section] = text.strip()
            table.setProperty("base_header_titles", base_titles)
            update_filter_headers(table)

    header = table.horizontalHeader()
    header.sectionClicked.connect(on_single_click)
    header.sectionDoubleClicked.connect(on_double_click)
    timer.timeout.connect(on_timer)
    table._header_rename_timer = timer
