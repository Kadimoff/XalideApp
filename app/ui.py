from __future__ import annotations

import re
import sys
from datetime import date, datetime
from pathlib import Path

from PySide6.QtCore import QEasingCurve, QEvent, QObject, QPoint, QPropertyAnimation, QSettings, Qt, QThread, QTimer, Signal
from PySide6.QtGui import QColor, QPainter, QPen, QShortcut, QTextDocument, QKeySequence
from PySide6.QtPrintSupport import QPrintDialog, QPrinter
from PySide6.QtWidgets import (
    QApplication,
    QAbstractItemView,
    QCompleter,
    QComboBox,
    QDialog,
    QDialogButtonBox,
    QFileDialog,
    QFormLayout,
    QFrame,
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
    QStackedWidget,
    QStyledItemDelegate,
    QTableWidget,
    QTableWidgetItem,
    QTabWidget,
    QVBoxLayout,
    QWidget,
)

from .database import (
    DB_PATH,
    TEMPLATES,
    add_audit_log,
    add_ledger_entry,
    backup_db,
    chart_series,
    clear_all_data,
    connect,
    create_empty_ledger_entry,
    create_party,
    daily_reports_for_party,
    dashboard_stats,
    debt_increase_rows,
    delete_ledger_entries,
    delete_parties,
    delete_products,
    init_db,
    ledger_for_party,
    party_detail,
    party_notes,
    period_stats,
    recompute_balances,
    report_rows,
    search_parties,
    search_products,
    template_breakdown,
    top_debtors,
    update_ledger_cell,
    update_party_cell,
    update_product_cell,
    upsert_product,
)
from .excel_exporter import export_styled_workbook, export_workbook, save_template
from .excel_importer import import_workbook
from .paths import resource_path, runtime_subdir


PERIODS = {"Günlük": "daily", "Həftəlik": "weekly", "Aylıq": "monthly", "İllik": "yearly"}
EDIT_COLUMNS = {
    1: "entry_date",
    2: "description",
    3: "quantity_in",
    4: "quantity_out",
    5: "price",
    6: "amount_in",
    7: "amount_out",
    8: "measure",
    9: "serial_no",
    10: "note",
}
PARTY_EDIT_COLUMNS = {1: "code", 3: "name", 4: "template_key", 6: "old_debt"}
PRODUCT_EDIT_COLUMNS = {1: "name", 2: "category", 3: "unit", 4: "quantity", 5: "last_price", 6: "note"}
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
    alternate-background-color: #f8fafc;
    gridline-color: #d9e3ee;
    border: 1px solid #d9e3ee;
    border-radius: 8px;
    selection-background-color: #dbeafe;
    selection-color: #111827;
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
"""


class ImportWorker(QThread):
    finished_ok = Signal(str)
    failed = Signal(str)

    def run(self) -> None:
        try:
            con = connect()
            init_db(con)
            xlsx = resource_path("Ofislər.xlsx")
            if xlsx.exists():
                backup_db()
                result = import_workbook(con, xlsx)
                self.finished_ok.emit(result.message)
            else:
                self.finished_ok.emit("Ofislər.xlsx tapılmadı, boş baza açıldı.")
        except Exception as exc:
            self.failed.emit(str(exc))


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
        self.setMinimumHeight(210)

    def set_values(self, values: list[float], labels: list[str] | None = None) -> None:
        self.series = [("", values, "#0f766e")]
        self.labels = labels or []
        self.update()

    def set_series(self, series: list[tuple[str, list[float], str]], labels: list[str] | None = None) -> None:
        self.series = series
        self.labels = labels or []
        self.update()

    def paintEvent(self, event):
        painter = QPainter(self)
        painter.setRenderHint(QPainter.Antialiasing)
        fm = painter.fontMetrics()
        rect = self.rect().adjusted(16, 40, -16, -18)
        painter.setPen(QPen(QColor("#334155"), 1))
        painter.drawText(16, 18, self.title)
        # legend — right-aligned on the same title row
        legend_items = [(lbl, clr) for lbl, _, clr in self.series if lbl]
        lx = self.rect().right() - 16
        for lbl, clr in reversed(legend_items):
            w = fm.horizontalAdvance(lbl)
            lx -= w
            painter.setPen(QPen(QColor(clr), 1))
            painter.drawText(lx, 18, lbl)
            painter.setBrush(QColor(clr))
            painter.setPen(Qt.NoPen)
            painter.drawEllipse(lx - 14, 9, 9, 9)
            lx -= 22
        painter.setPen(QPen(QColor("#94a3b8"), 1))
        painter.setBrush(Qt.NoBrush)
        painter.drawRoundedRect(rect, 8, 8)
        all_values = [v for _, vals, _ in self.series for v in vals] or [0]
        max_abs = max(abs(v) for v in all_values) or 1
        n_points = max((len(vals) for _, vals, _ in self.series), default=1)
        step = rect.width() / max(1, n_points - 1)
        zero_y = rect.center().y()
        painter.setPen(QPen(QColor("#64748b"), 1))
        painter.drawLine(rect.left(), zero_y, rect.right(), zero_y)
        for _s_idx, (label, values, color) in enumerate(self.series):
            graph_points = []
            for idx, value in enumerate(values):
                x = rect.left() + idx * step
                y = zero_y - (value / max_abs) * (rect.height() * 0.43)
                graph_points.append((x, y))
            painter.setPen(QPen(QColor(color), 2))
            for a, b in zip(graph_points, graph_points[1:]):
                painter.drawLine(a[0], a[1], b[0], b[1])
            painter.setBrush(QColor(color))
            painter.setPen(Qt.NoPen)
            for x, y in graph_points:
                painter.drawEllipse(x - 3, y - 3, 6, 6)
        if self.labels:
            painter.setPen(QPen(QColor("#334155"), 1))
            painter.drawText(rect.left(), rect.bottom() + 14, self.labels[0])
            painter.drawText(rect.right() - 80, rect.bottom() + 14, self.labels[-1])


class StatCard(QFrame):
    def __init__(self, title: str, accent: str = "#38e5c0"):
        super().__init__()
        self.setObjectName("GlowCard")
        layout = QVBoxLayout(self)
        label = QLabel(title)
        label.setObjectName("Muted")
        self.value = QLabel("0")
        self.value.setObjectName("CardValue")
        self.value.setStyleSheet(f"color: {accent};")
        layout.addWidget(label)
        layout.addWidget(self.value)

    def set_value(self, text: str) -> None:
        self.value.setText(text)


class ColumnFilterDialog(QDialog):
    def __init__(self, parent: QTableWidget, section: int, kind: str, title: str):
        super().__init__(parent)
        self.setWindowTitle(f"Filter: {title}")
        self.setMinimumWidth(360)
        self.cleared = False
        layout = QFormLayout(self)
        self.kind = kind
        self.operator = QComboBox()
        if kind == "number":
            options = [("Bərabərdir", "eq"), ("Böyükdür", "gt"), ("Kiçikdir", "lt"), ("Aralıq", "between")]
        elif kind == "date":
            options = [("Tarix bərabərdir", "eq"), ("Sonra", "gt"), ("Əvvəl", "lt"), ("Aralıq", "between")]
        else:
            options = [("Daxilində var", "contains"), ("Bərabərdir", "eq"), ("Başlayır", "starts")]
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
        layout.addRow("Şərt", self.operator)
        layout.addRow("Dəyər", self.value)
        layout.addRow("İkinci dəyər", self.value2)
        buttons = QDialogButtonBox(QDialogButtonBox.Ok | QDialogButtonBox.Cancel)
        clear_btn = buttons.addButton("Filteri sil", QDialogButtonBox.ResetRole)
        clear_btn.clicked.connect(self.clear_filter)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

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
        for key, template in TEMPLATES.items():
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
    def __init__(self):
        super().__init__()
        self.con = connect()
        init_db(self.con)
        self.pages: dict[str, int] = {}
        self.nav_buttons: dict[str, QPushButton] = {}
        self.selected_party_id: int | None = None
        self.editing_lock = False
        self.party_editing_lock = False
        self.product_editing_lock = False
        self._pending_full_refresh = False
        self._undo_stack: list[tuple[int, str, str]] = []
        self.setWindowTitle("E-Office Borc və Ticarət")
        self.resize(1380, 820)
        self.setStyleSheet(THEME)
        self._build()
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
        self.parties_btn = QPushButton("Müştərilər")
        self.debt_btn = QPushButton("Borc artımı")
        self.products_btn = QPushButton("Məhsullar / Anbar")
        self.reports_btn = QPushButton("Hesabatlar")
        self.io_btn = QPushButton("Import / Export")
        self.settings_btn = QPushButton("Ayarlar")
        for btn in (self.dashboard_btn, self.parties_btn, self.debt_btn, self.products_btn, self.reports_btn, self.io_btn, self.settings_btn):
            side.addWidget(btn)
        side.addStretch()
        self.status_label = QLabel("Hazır")
        self.status_label.setObjectName("Muted")
        side.addWidget(self.status_label)
        outer.addWidget(sidebar)

        self.stack = QStackedWidget()
        outer.addWidget(self.stack)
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
            "customers": self.parties_btn,
            "debt_increase": self.debt_btn,
            "products": self.products_btn,
            "reports": self.reports_btn,
            "io": self.io_btn,
            "settings": self.settings_btn,
        }
        self.dashboard_btn.clicked.connect(lambda: self.show_page("dashboard"))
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

    def _register_page(self, key: str, page: QWidget) -> None:
        self.pages[key] = self.stack.addWidget(page)

    def show_page(self, key: str) -> None:
        if key not in self.pages:
            return
        self.stack.setCurrentIndex(self.pages[key])
        for name, button in self.nav_buttons.items():
            active = name == key or (key == "customer_detail" and name == "customers")
            button.setProperty("active", active)
            button.style().unpolish(button)
            button.style().polish(button)
        if key == "io":
            self.load_import_history()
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

    def _period_combo(self) -> QComboBox:
        combo = QComboBox()
        for label, key in PERIODS.items():
            combo.addItem(label, key)
        combo.setCurrentText("Aylıq")
        return combo

    def _dashboard_page(self) -> None:
        page = QWidget()
        layout = QVBoxLayout(page)
        top = QHBoxLayout()
        header = QLabel("Dashboard")
        header.setObjectName("Title")
        self.dashboard_period = self._period_combo()
        top.addWidget(header)
        top.addStretch()
        top.addWidget(QLabel("Period"))
        top.addWidget(self.dashboard_period)
        layout.addLayout(top)

        cards = QGridLayout()
        self.card_parties = StatCard("Müştəri/ofis", "#35e5c4")
        self.card_entries = StatCard("Əməliyyat", "#42d8ff")
        self.card_receivable = StatCard("Bizə borc", "#27d17f")
        self.card_payable = StatCard("Bizim borc / avans", "#ffc857")
        self.card_period_in = StatCard("Period giriş", "#7cf0a8")
        self.card_period_out = StatCard("Period çıxış", "#2bc7e8")
        self.card_period_net = StatCard("Period net", "#d18cff")
        self.card_period_count = StatCard("Period aktivlik", "#55ffd0")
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
        self.main_chart = LineChart("Borc hərəkəti")
        lower.addWidget(self.main_chart, 2)
        side = QVBoxLayout()
        side.addWidget(QLabel("Ən böyük borclular"))
        self.top_table = SheetTable(0, 4)
        self.top_table.setHorizontalHeaderLabels(["Kod", "Ad", "Tip", "Cəmi"])
        enable_header_rename(self.top_table)
        enable_column_autofit(self.top_table, "dashboard_top")
        self.top_table.verticalHeader().setDefaultSectionSize(42)
        self.top_table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.top_table.cellDoubleClicked.connect(self._open_party_from_top_table)
        side.addWidget(self.top_table)
        side.addWidget(QLabel("Şablon bölgüsü"))
        self.template_table = SheetTable(0, 3)
        self.template_table.setHorizontalHeaderLabels(["Şablon", "Say", "Cəmi"])
        enable_header_rename(self.template_table)
        enable_column_autofit(self.template_table, "dashboard_templates")
        self.template_table.verticalHeader().setDefaultSectionSize(40)
        self.template_table.setEditTriggers(QAbstractItemView.DoubleClicked | QAbstractItemView.EditKeyPressed)
        side.addWidget(self.template_table)
        lower.addLayout(side, 1)
        layout.addLayout(lower)
        self.dashboard_period.currentIndexChanged.connect(self.load_dashboard)
        self._register_page("dashboard", page)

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
        self.party_total = StatCard("Cari balans")
        self.party_in = StatCard("Giriş")
        self.party_out = StatCard("Çıxış")
        self.party_entry_count = StatCard("Əməliyyat")
        for card in (self.party_total, self.party_in, self.party_out, self.party_entry_count):
            summary.addWidget(card)
        layout.addLayout(summary)

        self.detail_tabs = QTabWidget()
        self.ledger_table = SheetTable(0, 16)
        self.ledger_table.setHorizontalHeaderLabels(
            ["ID", "Tarix", "Məhsul/Məzmun", "Giriş", "Çıxış", "Qiymət", "Məbləğ giriş", "Məbləğ çıxış", "Ölçü", "S/N", "Qeyd", "Boş 1", "Boş 2", "Boş 3", "Boş 4", "Boş 5"]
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
        self.daily_report_table.setEditTriggers(QAbstractItemView.NoEditTriggers)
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
        top.addWidget(title)
        top.addWidget(self.debt_search, 1)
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
        self.debt_card_balance = StatCard("Yekun qalıq borc", "#f87171")
        self.debt_card_out = StatCard("Ümumi çıxış (borc)", "#fb923c")
        self.debt_card_in = StatCard("Ümumi giriş (ödəniş)", "#34d399")
        self.debt_card_count = StatCard("Əməliyyat sayı", "#60a5fa")
        for card in (self.debt_card_balance, self.debt_card_out, self.debt_card_in, self.debt_card_count):
            cards_row.addWidget(card)
        right_layout.addLayout(cards_row)

        self.debt_history_table = SheetTable(0, 6)
        self.debt_history_table.setHorizontalHeaderLabels(["Tarix", "Dəyişiklik", "Giriş (ödəniş)", "Çıxış (borc)", "Əməliyyat", "Məhsullar"])
        self.debt_history_table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.debt_history_table.verticalHeader().setDefaultSectionSize(40)
        enable_column_autofit(self.debt_history_table, "debt_history")
        right_layout.addWidget(self.debt_history_table)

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
        self.debt_customer_table.cellDoubleClicked.connect(lambda _r, _c: self.open_debt_customer())
        open_btn.clicked.connect(self.open_debt_customer)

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
        top.addWidget(title)
        top.addWidget(self.product_search, 1)
        top.addWidget(add_btn)
        layout.addLayout(top)
        self.product_table = SheetTable(0, 8)
        self.product_table.setHorizontalHeaderLabels(["ID", "Ad", "Kateqoriya", "Vahid", "Say", "Son qiymət", "Qeyd", "Yenilənib"])
        enable_header_rename(self.product_table)
        self.product_table.setColumnHidden(0, True)
        enable_column_autofit(self.product_table, "products")
        self.product_table.verticalHeader().setDefaultSectionSize(42)
        self.product_table.setEditTriggers(QAbstractItemView.DoubleClicked | QAbstractItemView.EditKeyPressed | QAbstractItemView.AnyKeyPressed)
        layout.addWidget(self.product_table)
        self._register_page("products", page)
        self._product_search_timer = QTimer()
        self._product_search_timer.setSingleShot(True)
        self._product_search_timer.setInterval(300)
        self._product_search_timer.timeout.connect(self.load_products)
        self.product_search.textChanged.connect(self._product_search_timer.start)
        self.product_table.itemChanged.connect(self.product_cell_changed)
        self.product_table._delete_row_callback = self.delete_selected_products
        add_btn.clicked.connect(self.add_product_row)
        enable_table_context_menu(self.product_table, self.add_product_row, self.delete_selected_products)

    def _reports_page(self) -> None:
        page = QWidget()
        layout = QVBoxLayout(page)
        top = QHBoxLayout()
        title = QLabel("Hesabatlar")
        title.setObjectName("Title")
        report_print_btn = QPushButton("Çap et")
        report_print_btn.setObjectName("Warn")
        report_export_btn = QPushButton("Excel export")
        report_export_btn.setObjectName("Accent")
        top.addWidget(title)
        top.addStretch()
        top.addWidget(report_print_btn)
        top.addWidget(report_export_btn)
        layout.addLayout(top)
        self.report_tabs = QTabWidget()
        self.report_tables: dict[str, QTableWidget] = {}
        for label, key in PERIODS.items():
            table = SheetTable(0, 7)
            table.setHorizontalHeaderLabels(["Kod", "Ad", "Şablon", "Giriş", "Çıxış", "Net", "Cari cəmi"])
            enable_header_rename(table)
            enable_column_autofit(table, f"reports_{key}")
            table.verticalHeader().setDefaultSectionSize(42)
            table.setEditTriggers(QAbstractItemView.NoEditTriggers)
            table.cellDoubleClicked.connect(self._open_party_from_report_row)
            self.report_tables[key] = table
            self.report_tabs.addTab(table, label)
        layout.addWidget(self.report_tabs)
        self._register_page("reports", page)
        report_print_btn.clicked.connect(self.print_current_report_tab)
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
        actions.addWidget(import_btn)
        actions.addWidget(pick_btn)
        actions.addWidget(export_btn)
        actions.addWidget(template_btn)
        actions.addWidget(backup_btn)
        actions.addStretch()
        layout.addLayout(actions)
        self.io_log = QLabel("")
        self.io_log.setObjectName("Muted")
        layout.addWidget(self.io_log)
        hist_label = QLabel("Import tarixçəsi")
        hist_label.setObjectName("Section")
        layout.addWidget(hist_label)
        self.import_history_table = SheetTable(0, 5)
        self.import_history_table.setHorizontalHeaderLabels(["Fayl", "Tarix", "Status", "Sətir sayı", "Xəta"])
        enable_column_autofit(self.import_history_table, "import_history")
        self.import_history_table.setEditTriggers(QAbstractItemView.NoEditTriggers)
        self.import_history_table.setAlternatingRowColors(True)
        layout.addWidget(self.import_history_table)
        import_btn.clicked.connect(self.start_import)
        pick_btn.clicked.connect(self.pick_and_import)
        export_btn.clicked.connect(self.export_all_styled)
        template_btn.clicked.connect(self.download_template)
        backup_btn.clicked.connect(self.make_backup)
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
        clear_card = _make_action_card(
            "Bütün dataları təmizlə",
            "Bütün müştəri, əməliyyat, məhsul və hesabat datalarını silir. Bu əməliyyat geri qaytarıla bilməz.",
            "Dataları təmizlə",
            "background:#dc2626;border-color:#b91c1c;color:#ffffff;font-weight:700;border-radius:7px;padding:10px;",
            self._settings_clear,
        )
        cards_row.addWidget(backup_card)
        cards_row.addWidget(restore_card)
        cards_row.addWidget(clear_card)
        cards_row.addStretch()
        layout.addLayout(cards_row)
        layout.addStretch()
        self._register_page("settings", page)

    def _pin_ok(self) -> bool:
        pin, ok = QInputDialog.getText(self, "PIN tələb olunur", "PIN kodu daxil edin:", QLineEdit.Password)
        if not ok:
            return False
        if pin.strip() != "2099":
            QMessageBox.warning(self, "Yanlış PIN", "Daxil edilən PIN yanlışdır.")
            return False
        return True

    def _settings_backup(self) -> None:
        if not self._pin_ok():
            return
        path = backup_db()
        if path:
            QMessageBox.information(self, "Backup", f"Backup uğurla yaradıldı:\n{path}")
        else:
            QMessageBox.warning(self, "Backup", "Baza faylı hələ yaradılmayıb.")

    def _settings_restore(self) -> None:
        if not self._pin_ok():
            return
        file_path, _ = QFileDialog.getOpenFileName(self, "Backup faylı seç", str(DB_PATH.parent / "backups"), "SQLite DB (*.db)")
        if not file_path:
            return
        confirm = QMessageBox.question(
            self, "Bərpa et",
            f"Seçilmiş backup:\n{file_path}\n\nMövcud baza əvəzlənəcək. Davam edirsiniz?",
            QMessageBox.Yes | QMessageBox.No,
        )
        if confirm != QMessageBox.Yes:
            return
        import shutil as _shutil
        backup_db()
        self.con.close()
        _shutil.copy2(file_path, DB_PATH)
        self.con = connect()
        init_db(self.con)
        self.refresh_all()
        QMessageBox.information(self, "Bərpa", "Backup uğurla yükləndi.")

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
        backup_db()
        clear_all_data(self.con)
        self.selected_party_id = None
        self._undo_stack.clear()
        self.refresh_all()
        QMessageBox.information(self, "Təmizləndi", "Bütün datalar silindi. Backup avtomatik yaradıldı.")

    def start_import(self) -> None:
        self.status_label.setText("Import gedir...")
        self.worker = ImportWorker()
        self.worker.finished_ok.connect(self.import_done)
        self.worker.failed.connect(self.import_failed)
        self.worker.start()

    def import_done(self, message: str) -> None:
        self.status_label.setText(message)
        if hasattr(self, "io_log"):
            self.io_log.setText(message)
        self.refresh_all()
        self.load_import_history()

    def import_failed(self, message: str) -> None:
        self.status_label.setText("Import xətası")
        QMessageBox.critical(self, "Import xətası", message)

    def refresh_all(self) -> None:
        self.load_dashboard()
        self.load_parties()
        self.load_debt_customers()
        self.load_products()

    def load_dashboard(self) -> None:
        stats = dashboard_stats(self.con)
        period = self.dashboard_period.currentData() if hasattr(self, "dashboard_period") else "monthly"
        pstats = period_stats(self.con, period)
        self.card_parties.set_value(str(int(stats["party_count"])))
        self.card_entries.set_value(str(int(stats["entries"])))
        self.card_receivable.set_value(f"{stats['receivable']:,.2f}")
        self.card_payable.set_value(f"{stats['payable']:,.2f}")
        self.card_period_in.set_value(f"{pstats['amount_in']:,.2f}")
        self.card_period_out.set_value(f"{pstats['amount_out']:,.2f}")
        self.card_period_net.set_value(f"{pstats['net']:,.2f}")
        self.card_period_count.set_value(str(int(pstats["entries"])))
        series = chart_series(self.con, period)
        buckets = [str(row["bucket"]) for row in series]
        self.main_chart.set_series(
            [
                ("Çıxış", [float(row["amount_out"] or 0) for row in series], "#0f766e"),
                ("Giriş", [float(row["amount_in"] or 0) for row in series], "#2563eb"),
            ],
            buckets,
        )
        self._fill_top_table()
        self._fill_template_table()

    def _fill_top_table(self) -> None:
        rows = top_debtors(self.con)
        self.top_table.setRowCount(len(rows))
        for r, row in enumerate(rows):
            vals = [row["code"], row["name"], self._template_name(row["template_key"]), f"{row['total']:,.2f}"]
            for c, val in enumerate(vals):
                self.top_table.setItem(r, c, QTableWidgetItem(str(val)))
        auto_size_new_table(self.top_table)

    def _fill_template_table(self) -> None:
        rows = template_breakdown(self.con)
        self.template_table.setRowCount(len(rows))
        for r, row in enumerate(rows):
            vals = [self._template_name(row["template_key"]), row["party_count"], f"{row['total']:,.2f}"]
            for c, val in enumerate(vals):
                self.template_table.setItem(r, c, QTableWidgetItem(str(val)))
        auto_size_new_table(self.template_table)

    def load_parties(self) -> None:
        self.party_editing_lock = True
        query = self.search.text() if hasattr(self, "search") else ""
        template_filter = self.template_filter.currentData() if hasattr(self, "template_filter") else ""
        rows = [row for row in search_parties(self.con, query, limit=500) if not template_filter or row["template_key"] == template_filter]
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
        if self.party_editing_lock or item.column() not in PARTY_EDIT_COLUMNS:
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

    def load_debt_customers(self) -> None:
        if not hasattr(self, "debt_customer_table"):
            return
        query = self.debt_search.text() if hasattr(self, "debt_search") else ""
        rows = list(search_parties(self.con, query, limit=500))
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
                self.debt_customer_table.setItem(r, c, item)
        auto_size_new_table(self.debt_customer_table)
        if rows and not self.debt_customer_table.selectedItems():
            self.debt_customer_table.selectRow(0)
        elif not rows:
            self.debt_history_table.setRowCount(0)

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
        detail = party_detail(self.con, party_id)
        if detail and hasattr(self, "debt_party_header"):
            tmpl = self._template_name(detail["template_key"])
            self.debt_party_header.setText(f"{detail['code']}  {detail['name']}  [{tmpl}]")
            self.debt_card_balance.set_value(f"{detail['total']:,.2f}")
            self.debt_card_out.set_value(f"{detail['amount_out']:,.2f}")
            self.debt_card_in.set_value(f"{detail['amount_in']:,.2f}")
            self.debt_card_count.set_value(str(detail["entry_count"]))
        rows = debt_increase_rows(self.con, party_id)
        self.debt_history_table.setRowCount(len(rows))
        for r, row in enumerate(rows):
            increase = float(row["increase"] or 0)
            products = str(row["products"] or "")
            if len(products) > 160:
                products = products[:157] + "..."
            if increase > 0.001:
                arrow = "▲  "
                row_bg = QColor("#fee2e2")
                change_color = QColor("#b91c1c")
            elif increase < -0.001:
                arrow = "▼  "
                row_bg = QColor("#dcfce7")
                change_color = QColor("#15803d")
            else:
                arrow = "—  "
                row_bg = QColor("#f8fafc")
                change_color = QColor("#64748b")
            vals = [
                format_date(row["debt_date"]),
                f"{arrow}{increase:,.2f}",
                f"{float(row['amount_in'] or 0):,.2f}",
                f"{float(row['amount_out'] or 0):,.2f}",
                str(row["entry_count"]),
                products,
            ]
            for c, val in enumerate(vals):
                item = QTableWidgetItem(val)
                item.setBackground(row_bg)
                if c in (1, 2, 3, 4):
                    item.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                if c == 1:
                    item.setForeground(change_color)
                    font = item.font()
                    font.setBold(True)
                    item.setFont(font)
                self.debt_history_table.setItem(r, c, item)
        auto_size_new_table(self.debt_history_table)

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
        detail = party_detail(self.con, party_id)
        if not detail:
            return
        template_key = detail["template_key"]
        self.party_title.setText(f"{detail['code']}  {detail['name']}")
        self.party_badge.setText(self._template_name(template_key))
        self.party_badge.setStyleSheet(f"background: {TEMPLATE_COLORS.get(template_key, '#155b69')}; color: #ffffff;")
        self.party_total.set_value(f"{detail['total']:,.2f}")
        self.party_in.set_value(f"{detail['amount_in']:,.2f}")
        self.party_out.set_value(f"{detail['amount_out']:,.2f}")
        self.party_entry_count.set_value(str(detail["entry_count"]))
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
        detail = party_detail(self.con, party_id)
        if not detail:
            return
        template_key = detail["template_key"]
        self.party_title.setText(f"{detail['code']}  {detail['name']}")
        self.party_badge.setText(self._template_name(template_key))
        self.party_badge.setStyleSheet(f"background: {TEMPLATE_COLORS.get(template_key, '#155b69')}; color: #061722;")
        self.party_total.set_value(f"{detail['total']:,.2f}")
        self.party_in.set_value(f"{detail['amount_in']:,.2f}")
        self.party_out.set_value(f"{detail['amount_out']:,.2f}")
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
            vals = [
                row["id"],
                format_date(row["entry_date"]),
                row["description"] or "",
                row["quantity_in"] or "",
                row["quantity_out"] or "",
                row["price"] or "",
                f"{row['amount_in']:,.2f}",
                f"{row['amount_out']:,.2f}",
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
        rows = daily_reports_for_party(self.con, party_id)
        self.daily_report_table.setRowCount(max(len(rows), 5))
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
                self.daily_report_table.setItem(r, c, item)
        auto_size_new_table(self.daily_report_table)

    def add_customer_row(self) -> None:
        if not self.selected_party_id:
            return
        entry_id = create_empty_ledger_entry(self.con, self.selected_party_id)
        recompute_balances(self.con)
        self._load_ledger(self.selected_party_id)
        self._refresh_after_ledger_edit()
        self.focus_ledger_entry(entry_id, 2)

    def insert_customer_row_at(self, row: int) -> None:
        if not self.selected_party_id:
            return
        entry_id = create_empty_ledger_entry(self.con, self.selected_party_id)
        recompute_balances(self.con)
        self._load_ledger(self.selected_party_id)
        self._refresh_after_ledger_edit()
        self.focus_ledger_entry(entry_id, 2)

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
        if self.editing_lock or item.column() not in EDIT_COLUMNS:
            return
        id_item = self.ledger_table.item(item.row(), 0)
        if not id_item or not id_item.text().strip():
            if not self.selected_party_id:
                return
            entry_id = create_empty_ledger_entry(self.con, self.selected_party_id)
            self.ledger_table.item(item.row(), 0).setText(str(entry_id))
        else:
            entry_id = int(id_item.text())
        field = EDIT_COLUMNS[item.column()]
        old_row = self.con.execute(f"SELECT {field} FROM ledger_entries WHERE id=?", (entry_id,)).fetchone()
        old_value = str(old_row[field] or "") if old_row and old_row[field] is not None else ""
        new_value = item.text().strip()
        try:
            update_ledger_cell(self.con, entry_id, field, new_value)
        except Exception as exc:
            QMessageBox.warning(self, "Dəyişiklik alınmadı", str(exc))
            return
        self._undo_stack.append((entry_id, field, old_value))
        if len(self._undo_stack) > 50:
            self._undo_stack.pop(0)
        if new_value != old_value:
            self._audit_ledger_change(entry_id, field, old_value, new_value)
        self._refresh_after_ledger_edit()

    def load_reports(self) -> None:
        if not hasattr(self, "report_tables"):
            return
        for period, table in self.report_tables.items():
            rows = report_rows(self.con, period)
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
                    if c == 2:
                        item.setForeground(QColor(TEMPLATE_COLORS.get(row["template_key"], "#e7fffb")))
                    table.setItem(r, c, item)
            auto_size_new_table(table)

    def load_products(self) -> None:
        if not hasattr(self, "product_table"):
            return
        self.product_editing_lock = True
        query = self.product_search.text() if hasattr(self, "product_search") else ""
        rows = search_products(self.con, query)
        self.product_table.setRowCount(max(len(rows) + 20, 20))
        for r in range(self.product_table.rowCount()):
            for c in range(8):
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
                row["note"] or "",
                format_date(row["updated_at"]),
            ]
            for c, val in enumerate(vals):
                item = QTableWidgetItem(str(val))
                if c in (4, 5):
                    item.setTextAlignment(Qt.AlignRight | Qt.AlignVCenter)
                if c not in PRODUCT_EDIT_COLUMNS:
                    item.setFlags(item.flags() & ~Qt.ItemIsEditable)
                self.product_table.setItem(r, c, item)
        auto_size_new_table(self.product_table)
        self.product_editing_lock = False

    def add_product_row(self) -> None:
        product_id = upsert_product(self.con, "Yeni məhsul")
        self.load_products()
        if product_id:
            for row in range(self.product_table.rowCount()):
                item = self.product_table.item(row, 0)
                if item and item.text() == str(product_id):
                    self.product_table.setCurrentCell(row, 1)
                    self.product_table.editItem(self.product_table.item(row, 1))
                    break

    def product_cell_changed(self, item: QTableWidgetItem) -> None:
        if self.product_editing_lock or item.column() not in PRODUCT_EDIT_COLUMNS:
            return
        id_item = self.product_table.item(item.row(), 0)
        if not id_item or not id_item.text().strip():
            if item.column() == 1 and item.text().strip():
                upsert_product(self.con, item.text().strip())
                self.load_products()
            return
        try:
            update_product_cell(self.con, int(id_item.text()), PRODUCT_EDIT_COLUMNS[item.column()], item.text().strip())
        except Exception as exc:
            QMessageBox.warning(self, "Dəyişiklik alınmadı", str(exc))
            self.load_products()

    def delete_selected_parties(self) -> None:
        rows = sorted({item.row() for item in self.party_table.selectedItems()})
        if not rows:
            return
        party_ids: list[int] = []
        names: list[str] = []
        for r in rows:
            id_item = self.party_table.item(r, 0)
            name_item = self.party_table.item(r, 2)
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

    def create_party_dialog(self) -> None:
        dialog = NewPartyDialog(self)
        if dialog.exec() != QDialog.Accepted:
            return
        data = dialog.values()
        if not data["name"]:
            QMessageBox.warning(self, "Ad lazımdır", "Müştəri/ofis adı boş ola bilməz.")
            return
        party_id = create_party(self.con, **data)
        if data["old_debt"]:
            add_ledger_entry(
                self.con,
                party_id=party_id,
                description="Başlanğıc qalıq",
                amount_out=max(data["old_debt"], 0),
                amount_in=abs(min(data["old_debt"], 0)),
                note=data["note"],
                source_sheet="manual",
                source_row=0,
                source_hash=f"manual:{party_id}:opening",
            )
        recompute_balances(self.con)
        self.refresh_all()
        self.selected_party_id = party_id
        self.load_selected_party_by_id(party_id)
        self.show_page("customer_detail")
        QMessageBox.information(self, "Yaradıldı", "Müştəri yaradıldı və hesabatlara bağlandı.")

    def export_all(self) -> None:
        path = export_workbook(self.con)
        self.io_log.setText(f"Export hazırdır: {path}")
        QMessageBox.information(self, "Export", f"Excel export yaradıldı:\n{path}")

    def export_all_styled(self) -> None:
        dest, _ = QFileDialog.getSaveFileName(
            self, "Stilizə Excel export saxla", "eoffice_export.xlsx", "Excel (*.xlsx)"
        )
        if not dest:
            return
        try:
            path = export_styled_workbook(self.con, output_dir=Path(dest).parent)
            import shutil as _sh
            _sh.move(str(path), dest)
            self.io_log.setText(f"Stilizə export hazırdır: {dest}")
            QMessageBox.information(self, "Export", f"Stilizə Excel export yaradıldı:\n{dest}")
        except Exception as exc:
            QMessageBox.critical(self, "Export xətası", str(exc))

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
        path = export_workbook(self.con, party_id=self.selected_party_id)
        QMessageBox.information(self, "Export", f"Müştəri export yaradıldı:\n{path}")

    def print_selected_customer(self) -> None:
        if not self.selected_party_id:
            QMessageBox.warning(self, "Müştəri seçin", "Əvvəl müştəri seçilməlidir.")
            return
        detail = party_detail(self.con, self.selected_party_id)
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
        rows = list(search_parties(self.con, self.search.text() if hasattr(self, "search") else "", limit=1000))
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
        path = backup_db()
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
        detail = party_detail(self.con, self.selected_party_id)
        if not detail:
            return
        self.party_total.set_value(f"{detail['total']:,.2f}")
        self.party_in.set_value(f"{detail['amount_in']:,.2f}")
        self.party_out.set_value(f"{detail['amount_out']:,.2f}")
        self.party_entry_count.set_value(str(detail["entry_count"]))
        self.status_label.setText(f"Balans: {detail['total']:,.2f}")
        self._pending_full_refresh = True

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
        table = self.report_tables.get(list(PERIODS.values())[self.report_tabs.currentIndex()])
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
        period_keys = list(PERIODS.values())
        period_labels = list(PERIODS.keys())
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
                f"<td>{table.item(r, c).text() if table.item(r, c) else ''}</td>"
                for c in range(table.columnCount())
            )
            rows_html += f"<tr>{cells}</tr>"
        headers = "".join(
            f"<th>{table.horizontalHeaderItem(c).text() if table.horizontalHeaderItem(c) else ''}</th>"
            for c in range(table.columnCount())
        )
        html = (
            f"<h2>Hesabat — {label}</h2>"
            f"<p>Çap tarixi: {format_date(date.today().isoformat())}</p>"
            "<table border='1' cellspacing='0' cellpadding='4'>"
            f"<tr>{headers}</tr>{rows_html}</table>"
        )
        print_html(self, html, f"Hesabat_{label}")

    def export_current_report_tab(self) -> None:
        from .excel_exporter import export_report_table
        period_keys = list(PERIODS.values())
        period_labels = list(PERIODS.keys())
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
        path = export_report_table(headers, rows, label)
        QMessageBox.information(self, "Export", f"Hesabat export edildi:\n{path}")

    def pick_and_import(self) -> None:
        path, _ = QFileDialog.getOpenFileName(self, "Excel faylı seç", "", "Excel faylları (*.xlsx *.xls)")
        if not path:
            return
        self.status_label.setText("Import gedir...")
        self._custom_import_path = Path(path)
        self.worker = ImportWorker()
        self.worker._custom_path = Path(path)
        original_run = self.worker.run

        def patched_run():
            try:
                con = connect()
                init_db(con)
                xlsx = self.worker._custom_path
                backup_db()
                result = import_workbook(con, xlsx)
                self.worker.finished_ok.emit(result.message)
            except Exception as exc:
                self.worker.failed.emit(str(exc))

        self.worker.run = patched_run
        self.worker.finished_ok.connect(self.import_done)
        self.worker.failed.connect(self.import_failed)
        self.worker.start()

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

    def _template_name(self, key: str) -> str:
        return TEMPLATES.get(key, TEMPLATES["sale"]).name

    def product_names(self) -> list[str]:
        names: list[str] = []
        seen: set[str] = set()
        for row in search_products(self.con, "", limit=1000):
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
    output_dir = runtime_subdir("exports")
    stamp = datetime.now().strftime("%d.%m.%Y_%H-%M")
    safe_title = re.sub(r"[^\w\- .#()]+", "_", title, flags=re.UNICODE).strip() or "E-Office"
    printer.setOutputFileName(str((output_dir / f"{safe_title}_{stamp}.pdf").resolve()))
    dialog = QPrintDialog(printer, parent)
    if dialog.exec() != QDialog.Accepted:
        return
    document = QTextDocument()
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
    return needle in current_text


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

    settings_key = f"tables/{key}/widths"
    saved = str(SETTINGS.value(settings_key, "") or "")
    restored = False
    if saved:
        widths = [int(part) for part in saved.split(",") if part.isdigit()]
        for section, width in enumerate(widths[: table.columnCount()]):
            if width > 0:
                table.setColumnWidth(section, width)
                restored = True

    table.setProperty("column_widths_key", key)
    table.setProperty("needs_initial_autofit", not restored)

    def save_widths() -> None:
        widths = [str(table.columnWidth(section)) for section in range(table.columnCount())]
        SETTINGS.setValue(settings_key, ",".join(widths))

    def fit_section(section: int) -> None:
        table.resizeColumnToContents(section)
        save_widths()

    header.sectionResized.connect(lambda _section, _old, _new: save_widths())
    if hasattr(header, "sectionHandleDoubleClicked"):
        header.sectionHandleDoubleClicked.connect(fit_section)


def auto_size_new_table(table: QTableWidget) -> None:
    if not table.property("needs_initial_autofit"):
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
        text, ok = QInputDialog.getText(table, "Sütun adı", "Yeni sütun adı:", text=current)
        if ok and text.strip():
            table.setHorizontalHeaderItem(section, QTableWidgetItem(text.strip()))

    header = table.horizontalHeader()
    header.sectionClicked.connect(on_single_click)
    header.sectionDoubleClicked.connect(on_double_click)
    timer.timeout.connect(on_timer)
    table._header_rename_timer = timer
