#code made my Praise Kallah
import sys
import os
import sqlite3
from datetime import date

from PyQt6.QtCore import Qt, QDate
from PyQt6.QtGui import QFont, QDoubleValidator, QAction
from PyQt6.QtWidgets import (
    QApplication, QWidget, QVBoxLayout, QHBoxLayout, QLabel, QLineEdit, QPushButton,
    QTableWidget, QTableWidgetItem, QMessageBox, QComboBox, QDateEdit, QFileDialog,
    QHeaderView, QDialog, QFormLayout, QDialogButtonBox, QCheckBox, QSpacerItem, QSizePolicy
)

# Matplotlib embedded canvas
from matplotlib.backends.backend_qtagg import FigureCanvasQTAgg as FigureCanvas
from matplotlib.figure import Figure

# Try pandas (optional for Excel export)
try:
    import pandas as pd
    HAS_PANDAS = True
except Exception:
    HAS_PANDAS = False


DB_NAME = "expenses.db"


DARK_QSS = """
QWidget {
    background-color: #121212;
    color: #ffffff;
    font-size: 14px;
}
QLineEdit, QComboBox, QDateEdit {
    padding: 6px;
    border: 1px solid #555;
    border-radius: 5px;
    background-color: #1e1e1e;
    color: #ffffff;
}
QPushButton {
    background-color: #2d89ef;
    border: none;
    padding: 8px 14px;
    border-radius: 6px;
    color: white;
    font-weight: 600;
}
QPushButton:hover { background-color: #1b5eaa; }
QTableWidget {
    background-color: #1e1e1e;
    gridline-color: #444;
    selection-background-color: #2d89ef;
    selection-color: white;
}
QHeaderView::section {
    background-color: #2d2d2d;
    color: #ffffff;
    padding: 6px;
    border: 1px solid #444;
}
QToolTip { color: white; background-color: #2d2d2d; border: 1px solid #444; }
"""

LIGHT_QSS = """
QWidget {
    background-color: #f7f7f7;
    color: #222;
    font-size: 14px;
}
QLineEdit, QComboBox, QDateEdit {
    padding: 6px;
    border: 1px solid #bbb;
    border-radius: 5px;
    background-color: #ffffff;
    color: #222;
}
QPushButton {
    background-color: #1976d2;
    border: none;
    padding: 8px 14px;
    border-radius: 6px;
    color: white;
    font-weight: 600;
}
QPushButton:hover { background-color: #125ea6; }
QTableWidget {
    background-color: #ffffff;
    gridline-color: #ddd;
    selection-background-color: #1976d2;
    selection-color: white;
}
QHeaderView::section {
    background-color: #e9e9e9;
    color: #222;
    padding: 6px;
    border: 1px solid #d0d0d0;
}
QToolTip { color: #222; background-color: #ffffe0; border: 1px solid #ccc; }
"""


def init_db():
    conn = sqlite3.connect(DB_NAME)
    cur = conn.cursor()
    cur.execute("""
        CREATE TABLE IF NOT EXISTS users (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            username TEXT UNIQUE NOT NULL
        )
    """)
    cur.execute("""
        CREATE TABLE IF NOT EXISTS expenses (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            user_id INTEGER NOT NULL,
            amount REAL NOT NULL,
            category TEXT NOT NULL,
            date TEXT NOT NULL,
            note TEXT,
            FOREIGN KEY (user_id) REFERENCES users(id)
        )
    """)
    conn.commit()
    conn.close()


class LoginDialog(QDialog):
    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Login / Create User")
        self.username = None

        layout = QVBoxLayout(self)
        form = QFormLayout()
        self.username_input = QLineEdit()
        self.username_input.setPlaceholderText("Enter a username (e.g., praise)")
        form.addRow("Username:", self.username_input)
        layout.addLayout(form)

        buttons = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok |
                                   QDialogButtonBox.StandardButton.Cancel)
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        layout.addWidget(buttons)

    def accept(self):
        name = self.username_input.text().strip()
        if not name:
            QMessageBox.warning(self, "Missing", "Please enter a username.")
            return
        self.username = name
        super().accept()


class ExpenseTracker(QWidget):
    def __init__(self, user_id: int, username: str):
        super().__init__()
        self.user_id = user_id
        self.username = username

        self.setWindowTitle(f"💰 Expense Tracker — {self.username}")
        self.resize(1000, 720)

        self._build_ui()
        self._wire_events()
        self._load_categories()
        self.load_expenses()  # initial load

    # ---------------- UI ----------------
    def _build_ui(self):
        main = QVBoxLayout(self)

        # Header
        header = QHBoxLayout()
        title = QLabel("Personal Expense Tracker")
        title.setFont(QFont("Arial", 20, QFont.Weight.Bold))
        header.addWidget(title)
        header.addStretch(1)

        self.theme_toggle = QCheckBox("Dark mode")
        self.theme_toggle.setChecked(True)  # default dark
        header.addWidget(self.theme_toggle)

        main.addLayout(header)

        # Input row
        input_row = QHBoxLayout()

        self.amount_input = QLineEdit()
        self.amount_input.setPlaceholderText("Amount (e.g., 2500)")
        self.amount_input.setValidator(QDoubleValidator(0.0, 1e12, 2))

        self.category_input = QComboBox()
        self.category_input.setEditable(True)
        self.category_input.setInsertPolicy(QComboBox.InsertPolicy.InsertAtTop)
        self.category_input.setPlaceholderText("Category")

        self.date_input = QDateEdit()
        self.date_input.setCalendarPopup(True)
        self.date_input.setDate(QDate.currentDate())
        self.date_input.setDisplayFormat("yyyy-MM-dd")

        self.note_input = QLineEdit()
        self.note_input.setPlaceholderText("Note (optional)")

        self.add_btn = QPushButton("Add Expense")

        input_row.addWidget(QLabel("Amount"))
        input_row.addWidget(self.amount_input)
        input_row.addWidget(QLabel("Category"))
        input_row.addWidget(self.category_input)
        input_row.addWidget(QLabel("Date"))
        input_row.addWidget(self.date_input)
        input_row.addWidget(QLabel("Note"))
        input_row.addWidget(self.note_input)
        input_row.addWidget(self.add_btn)

        main.addLayout(input_row)

        # Filters row
        filters = QHBoxLayout()
        self.filter_text = QLineEdit()
        self.filter_text.setPlaceholderText("Search (category/note)…")

        self.filter_category = QComboBox()
        self.filter_category.addItem("All")
        self.filter_category.setEditable(False)

        self.from_date = QDateEdit()
        self.from_date.setCalendarPopup(True)
        self.from_date.setDisplayFormat("yyyy-MM-dd")
        self.from_date.setDate(QDate.currentDate().addMonths(-1))

        self.to_date = QDateEdit()
        self.to_date.setCalendarPopup(True)
        self.to_date.setDisplayFormat("yyyy-MM-dd")
        self.to_date.setDate(QDate.currentDate())

        self.apply_filter_btn = QPushButton("Apply Filters")
        self.reset_filter_btn = QPushButton("Reset")

        filters.addWidget(QLabel("Search"))
        filters.addWidget(self.filter_text)
        filters.addWidget(QLabel("Category"))
        filters.addWidget(self.filter_category)
        filters.addWidget(QLabel("From"))
        filters.addWidget(self.from_date)
        filters.addWidget(QLabel("To"))
        filters.addWidget(self.to_date)
        filters.addWidget(self.apply_filter_btn)
        filters.addWidget(self.reset_filter_btn)

        main.addLayout(filters)

        # Action row
        actions = QHBoxLayout()
        self.delete_btn = QPushButton("Delete Selected")
        self.export_csv_btn = QPushButton("Export CSV")
        self.export_xlsx_btn = QPushButton("Export Excel (.xlsx)")
        actions.addWidget(self.delete_btn)
        actions.addItem(QSpacerItem(40, 10, QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Minimum))
        actions.addWidget(self.export_csv_btn)
        actions.addWidget(self.export_xlsx_btn)
        main.addLayout(actions)

        # Table
        self.table = QTableWidget()
        self.table.setColumnCount(5)
        self.table.setHorizontalHeaderLabels(["ID", "Amount", "Category", "Date", "Note"])
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        self.table.setSelectionBehavior(QTableWidget.SelectionBehavior.SelectRows)
        self.table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        main.addWidget(self.table)

        # Chart
        self.figure = Figure(figsize=(5, 3))
        self.canvas = FigureCanvas(self.figure)
        main.addWidget(self.canvas)

    def _wire_events(self):
        self.add_btn.clicked.connect(self.add_expense)
        self.apply_filter_btn.clicked.connect(self.load_expenses)
        self.reset_filter_btn.clicked.connect(self.reset_filters)
        self.delete_btn.clicked.connect(self.delete_selected)
        self.export_csv_btn.clicked.connect(self.export_csv)
        self.export_xlsx_btn.clicked.connect(self.export_xlsx)
        self.theme_toggle.stateChanged.connect(self._apply_theme)

    def _apply_theme(self):
        # This method will be overridden by main() to call app.setStyleSheet
        pass

    # ------------- Data helpers -------------
    def _load_categories(self):
        # Seed some common categories (only if new)
        defaults = ["Food", "Transport", "Bills", "Shopping", "Entertainment", "Health", "Education", "Other"]
        for c in defaults[::-1]:
            if self.category_input.findText(c, Qt.MatchFlag.MatchFixedString) == -1:
                self.category_input.insertItem(0, c)
        # Mirror to filter dropdown (unique set with "All" at top)
        self.filter_category.clear()
        self.filter_category.addItem("All")
        for c in sorted(defaults):
            self.filter_category.addItem(c)

        # Also append any categories already in DB for this user
        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()
        cur.execute("SELECT DISTINCT category FROM expenses WHERE user_id = ?", (self.user_id,))
        rows = cur.fetchall()
        conn.close()
        for (c,) in rows:
            if self.category_input.findText(c) == -1:
                self.category_input.addItem(c)
            if self.filter_category.findText(c) == -1:
                self.filter_category.addItem(c)

    def _filters_sql_and_params(self):
        sql = "SELECT id, amount, category, date, note FROM expenses WHERE user_id = ?"
        params = [self.user_id]

        # Category filter
        cat = self.filter_category.currentText()
        if cat and cat != "All":
            sql += " AND category = ?"
            params.append(cat)

        # Search text (category or note)
        txt = self.filter_text.text().strip()
        if txt:
            sql += " AND (LOWER(category) LIKE ? OR LOWER(note) LIKE ?)"
            like = f"%{txt.lower()}%"
            params.extend([like, like])

        # Date range
        from_d = self.from_date.date().toString("yyyy-MM-dd")
        to_d = self.to_date.date().toString("yyyy-MM-dd")
        if from_d:
            sql += " AND date >= ?"
            params.append(from_d)
        if to_d:
            sql += " AND date <= ?"
            params.append(to_d)

        sql += " ORDER BY date DESC, id DESC"
        return sql, params

    # ------------- CRUD & UI updates -------------
    def add_expense(self):
        amount_text = self.amount_input.text().strip()
        category = self.category_input.currentText().strip()
        note = self.note_input.text().strip()
        qd = self.date_input.date()
        d = qd.toString("yyyy-MM-dd")

        if not amount_text or not category:
            QMessageBox.warning(self, "Missing", "Amount and Category are required.")
            return
        try:
            amount = float(amount_text)
            if amount <= 0:
                raise ValueError
        except ValueError:
            QMessageBox.warning(self, "Invalid", "Amount must be a positive number.")
            return

        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()
        cur.execute(
            "INSERT INTO expenses (user_id, amount, category, date, note) VALUES (?, ?, ?, ?, ?)",
            (self.user_id, amount, category, d, note)
        )
        conn.commit()
        conn.close()

        # Ensure category lists are aware of the new category
        if self.filter_category.findText(category) == -1:
            self.filter_category.addItem(category)
        if self.category_input.findText(category) == -1:
            self.category_input.addItem(category)

        # Clear inputs
        self.amount_input.clear()
        self.note_input.clear()
        self.date_input.setDate(QDate.currentDate())

        self.load_expenses()

    def load_expenses(self):
        sql, params = self._filters_sql_and_params()

        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()
        cur.execute(sql, params)
        rows = cur.fetchall()
        conn.close()

        self.table.setRowCount(len(rows))
        for i, (rid, amount, category, d, note) in enumerate(rows):
            self.table.setItem(i, 0, QTableWidgetItem(str(rid)))
            self.table.setItem(i, 1, QTableWidgetItem(f"{amount:.2f}"))
            self.table.setItem(i, 2, QTableWidgetItem(category))
            self.table.setItem(i, 3, QTableWidgetItem(d))
            self.table.setItem(i, 4, QTableWidgetItem(note or ""))

        self._update_chart(rows)

    def reset_filters(self):
        self.filter_text.clear()
        # keep "All"
        self.filter_category.setCurrentIndex(0)
        self.from_date.setDate(QDate.currentDate().addMonths(-1))
        self.to_date.setDate(QDate.currentDate())
        self.load_expenses()

    def delete_selected(self):
        selected = self.table.selectedItems()
        if not selected:
            QMessageBox.information(self, "No selection", "Select a row to delete.")
            return
        row = selected[0].row()
        rid_item = self.table.item(row, 0)
        if not rid_item:
            return
        rid = rid_item.text()

        confirm = QMessageBox.question(
            self, "Confirm delete", "Delete the selected expense?",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No
        )
        if confirm != QMessageBox.StandardButton.Yes:
            return

        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()
        cur.execute("DELETE FROM expenses WHERE id = ? AND user_id = ?", (rid, self.user_id))
        conn.commit()
        conn.close()

        self.load_expenses()

    # ------------- Export -------------
    def export_csv(self):
        path, _ = QFileDialog.getSaveFileName(self, "Export CSV", "expenses.csv", "CSV Files (*.csv)")
        if not path:
            return
        # Get current filtered data
        sql, params = self._filters_sql_and_params()
        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()
        cur.execute(sql, params)
        rows = cur.fetchall()
        conn.close()

        try:
            import csv
            with open(path, "w", newline="", encoding="utf-8") as f:
                writer = csv.writer(f)
                writer.writerow(["ID", "Amount", "Category", "Date", "Note"])
                for r in rows:
                    writer.writerow(r)
            QMessageBox.information(self, "Exported", f"CSV exported to:\n{path}")
        except Exception as e:
            QMessageBox.critical(self, "Error", f"Failed to export CSV:\n{e}")

    def export_xlsx(self):
        path, _ = QFileDialog.getSaveFileName(self, "Export Excel", "expenses.xlsx", "Excel Files (*.xlsx)")
        if not path:
            return

        sql, params = self._filters_sql_and_params()
        conn = sqlite3.connect(DB_NAME)
        cur = conn.cursor()
        cur.execute(sql, params)
        rows = cur.fetchall()
        conn.close()

        if not HAS_PANDAS:
            QMessageBox.warning(
                self,
                "Pandas required",
                "Excel export needs pandas + openpyxl installed.\n"
                "Install with:\n\npip install pandas openpyxl\n\nFalling back to CSV would work."
            )
            return
        try:
            df = pd.DataFrame(rows, columns=["ID", "Amount", "Category", "Date", "Note"])
            df.to_excel(path, index=False)
            QMessageBox.information(self, "Exported", f"Excel exported to:\n{path}")
        except Exception as e:
            QMessageBox.critical(self, "Error", f"Failed to export Excel:\n{e}")

    # ------------- Chart -------------
    def _update_chart(self, rows):
        self.figure.clear()
        ax = self.figure.add_subplot(111)

        totals = {}
        for _rid, amount, category, _d, _note in rows:
            try:
                totals[category] = totals.get(category, 0.0) + float(amount)
            except Exception:
                pass

        if totals:
            ax.pie(totals.values(), labels=totals.keys(), autopct="%1.1f%%")
            ax.set_title("Expenses by Category")
        else:
            ax.text(0.5, 0.5, "No Data", ha="center", va="center", transform=ax.transAxes)
            ax.set_xticks([])
            ax.set_yticks([])

        self.canvas.draw()


def get_or_create_user(username: str) -> int:
    conn = sqlite3.connect(DB_NAME)
    cur = conn.cursor()
    # Create if not exists
    cur.execute("INSERT OR IGNORE INTO users (username) VALUES (?)", (username,))
    conn.commit()
    cur.execute("SELECT id FROM users WHERE username = ?", (username,))
    row = cur.fetchone()
    conn.close()
    return row[0]


def main():
    init_db()
    app = QApplication(sys.argv)

    # Login dialog
    dlg = LoginDialog()
    if dlg.exec() != QDialog.DialogCode.Accepted:
        sys.exit(0)
    username = dlg.username
    user_id = get_or_create_user(username)

    window = ExpenseTracker(user_id, username)

    # Wire theme toggling to app stylesheet
    def apply_theme():
        app.setStyleSheet(DARK_QSS if window.theme_toggle.isChecked() else LIGHT_QSS)

    window._apply_theme = apply_theme  # override placeholder
    apply_theme()  # initial
    window.theme_toggle.stateChanged.connect(apply_theme)

    window.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()


#code made my Praise Kallah