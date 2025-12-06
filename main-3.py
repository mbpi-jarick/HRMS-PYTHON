# hrms_final_v2_fixed.py
# A complete, single-file HRMS application with a secure login system, role-based permissions,
# a scrollable employee form, and fixes for TypeError and LeaveTab display.

import sys
import os
import shutil
import hashlib
import psycopg2
from psycopg2 import sql
from psycopg2.extensions import ISOLATION_LEVEL_AUTOCOMMIT
from datetime import datetime

# --- UI & PLOTTING ---
from PyQt6.QtWidgets import (
    QApplication, QMainWindow, QTabWidget, QWidget, QVBoxLayout, QHBoxLayout,
    QLabel, QFrame, QFormLayout, QLineEdit, QPushButton,
    QTableWidget, QTableWidgetItem, QDateEdit, QHeaderView,
    QAbstractItemView, QMessageBox, QGroupBox, QComboBox, QTextEdit,
    QFileDialog, QInputDialog, QDialog, QDialogButtonBox, QScrollArea
)
from PyQt6.QtCore import Qt, QDate, QUrl
from PyQt6.QtGui import QFont, QDesktopServices
from matplotlib.backends.backend_qtagg import FigureCanvasQTAgg as FigureCanvas
from matplotlib.figure import Figure
import matplotlib

# --- REPORTING LIBS ---
from reportlab.platypus import SimpleDocTemplate, Table, TableStyle, Paragraph, Spacer
from reportlab.lib.styles import getSampleStyleSheet
from reportlab.lib import colors
from reportlab.lib.units import inch
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill

matplotlib.use('QtAgg')

# =============================================================================
# 1. GLOBAL CONFIG & STYLESHEET
# =============================================================================
MATERIAL_STYLESHEET = """
QWidget { background-color: #f5f5f5; font-family: 'Segoe UI'; font-size: 10pt; }
QGroupBox { background-color: #ffffff; border: 1px solid #e0e0e0; border-radius: 8px; margin-top: 1ex; font-weight: bold; color: #212121; }
QGroupBox::title { subcontrol-origin: margin; subcontrol-position: top left; padding: 0 10px; background-color: #ffffff; left: 10px; }
QLabel { color: #424242; background-color: transparent; }
QLineEdit, QDateEdit, QTextEdit, QComboBox { background-color: #fafafa; border: 1px solid #bdbdbd; border-radius: 4px; padding: 6px; color: #212121; }
QLineEdit:focus, QDateEdit:focus, QTextEdit:focus, QComboBox:focus { border: 1px solid #3f51b5; }
QPushButton { background-color: #3f51b5; color: white; border: none; padding: 8px 16px; border-radius: 4px; font-weight: bold; }
QPushButton:hover { background-color: #303f9f; } QPushButton:pressed { background-color: #1a237e; }
QPushButton:disabled { background-color: #e0e0e0; color: #9e9e9e; }
QPushButton#clear_button { background-color: #607d8b; } QPushButton#clear_button:hover { background-color: #546e7a; }
QTabWidget::pane { border: 1px solid #e0e0e0; background-color: #ffffff; border-top: none; }
QTabBar::tab { background: #f5f5f5; border: 1px solid #e0e0e0; border-bottom: none; border-top-left-radius: 4px; border-top-right-radius: 4px; min-width: 150px; padding: 8px; font-weight: bold; color: #757575; }
QTabBar::tab:selected { background: #ffffff; color: #3f51b5; }
QTableWidget { background-color: #ffffff; border: 1px solid #e0e0e0; gridline-color: #eeeeee; selection-background-color: #E8EAF6; selection-color: #212121; }
QHeaderView::section { background-color: #eeeeee; padding: 6px; border: 1px solid #e0e0e0; font-weight: bold; color: #424242; }
"""

DB_CONFIG = {'host': '192.168.1.13', 'port': '5432', 'user': 'postgres', 'password': 'mbpi'}
DB_NAME = 'hrms_db'
DOCUMENTS_BASE_DIR = "hrms_documents"
PASSWORD_SALT = "a_hardcoded_salt_is_better_than_no_salt_but_change_me"


# =============================================================================
# 2. DATABASE LOGIC
# =============================================================================
class Database:
    def __init__(self):
        self.conn = None
        self.cursor = None

    def connect_to_server(self):
        try:
            conn = psycopg2.connect(**DB_CONFIG, dbname='postgres')
            conn.set_isolation_level(ISOLATION_LEVEL_AUTOCOMMIT)
            return conn
        except psycopg2.OperationalError as e:
            QMessageBox.critical(None, "DB Connection Error", f"Could not connect to PostgreSQL server.\n\n{e}")
            return None

    def create_database_if_not_exists(self):
        server_conn = self.connect_to_server()
        if not server_conn: return False
        cursor = server_conn.cursor()
        try:
            cursor.execute(sql.SQL("SELECT 1 FROM pg_database WHERE datname = %s"), [DB_NAME])
            if not cursor.fetchone():
                cursor.execute(sql.SQL("CREATE DATABASE {}").format(sql.Identifier(DB_NAME)))
            return True
        finally:
            cursor.close()
            server_conn.close()

    def connect_to_hrms_db(self):
        try:
            self.conn = psycopg2.connect(**DB_CONFIG, dbname=DB_NAME)
            self.cursor = self.conn.cursor()
            return True
        except psycopg2.OperationalError:
            return False

    def create_tables_if_not_exists(self):
        if not self.conn: return
        self.execute_query("""
            CREATE TABLE IF NOT EXISTS employees (
                employeeno VARCHAR(50) PRIMARY KEY, name VARCHAR(255) NOT NULL, date_hired DATE, date_regular DATE,
                date_endo DATE, position VARCHAR(100), promoted_to VARCHAR(100), date_effectivity DATE, address TEXT,
                tel_no VARCHAR(50), birth_date DATE, email_add VARCHAR(100), sss_account VARCHAR(50),
                phic_account VARCHAR(50), tin_no VARCHAR(50), pag_ibig VARCHAR(50), age INTEGER,
                notif_for_endo BOOLEAN DEFAULT FALSE, date_resigned DATE, memo_notif TEXT, leave_date DATE,
                reason_for_leave TEXT, medical_status VARCHAR(100), medical_year INTEGER,
                person_in_case VARCHAR(255), emergency_tel VARCHAR(50), relationship VARCHAR(50)
            );""")
        try:
            self.cursor.execute(
                "ALTER TABLE employees ADD COLUMN IF NOT EXISTS leave_credits NUMERIC(5, 2) DEFAULT 15.0;")
            self.conn.commit()
        except psycopg2.Error:
            self.conn.rollback()

        self.execute_query("""
            CREATE TABLE IF NOT EXISTS leaves (
                leave_id SERIAL PRIMARY KEY, employeeno VARCHAR(50) REFERENCES employees(employeeno) ON DELETE CASCADE,
                leave_type VARCHAR(50) NOT NULL, start_date DATE NOT NULL, end_date DATE NOT NULL,
                reason TEXT, status VARCHAR(20) DEFAULT 'Pending'
            );""")
        self.execute_query("""
            CREATE TABLE IF NOT EXISTS documents (
                doc_id SERIAL PRIMARY KEY, employeeno VARCHAR(50) REFERENCES employees(employeeno) ON DELETE CASCADE,
                doc_name TEXT NOT NULL, file_path TEXT NOT NULL
            );""")
        self.execute_query("""
            CREATE TABLE IF NOT EXISTS users (
                id SERIAL PRIMARY KEY, username VARCHAR(50) UNIQUE NOT NULL,
                password_hash TEXT NOT NULL, role VARCHAR(20) NOT NULL
            );""")
        if not self.fetch_one("SELECT * FROM users"):
            hashed_pass = self.hash_password('admin')
            self.execute_query("INSERT INTO users (username, password_hash, role) VALUES (%s, %s, %s)",
                               ('admin', hashed_pass, 'Admin'))
            print("Default admin user created with password 'admin'.")
        print("All tables checked and are ready.")

    def execute_query(self, query, params=None):
        try:
            self.cursor.execute(query, params or ());
            self.conn.commit();
            return True
        except psycopg2.Error as e:
            self.conn.rollback();
            print(f"Query failed: {e}");
            return False

    def fetch_all(self, query, params=None):
        try:
            self.cursor.execute(query, params or ());
            return self.cursor.fetchall()
        except psycopg2.Error:
            return []

    def fetch_one(self, query, params=None):
        try:
            self.cursor.execute(query, params or ());
            return self.cursor.fetchone()
        except psycopg2.Error:
            return None

    def hash_password(self, password):
        salted_password = password + PASSWORD_SALT
        return hashlib.sha256(salted_password.encode()).hexdigest()

    def check_password(self, username, password):
        user = self.fetch_one("SELECT password_hash, role FROM users WHERE username = %s", (username,))
        if user and user[0] == self.hash_password(password):
            return user[1]
        return None

    def get_all_employees(self):
        return self.fetch_all("SELECT * FROM employees ORDER BY name")

    def add_leave_request(self, e, l, s, d, r):
        return self.execute_query(
            "INSERT INTO leaves (employeeno, leave_type, start_date, end_date, reason) VALUES (%s, %s, %s, %s, %s)",
            (e, l, s, d, r))

    def get_leaves_by_status(self, s="Pending"):
        return self.fetch_all(
            "SELECT l.leave_id, l.employeeno, e.name, l.leave_type, l.start_date, l.end_date, l.reason, l.status FROM leaves l JOIN employees e ON l.employeeno = e.employeeno WHERE l.status = %s ORDER BY l.start_date",
            (s,))

    def update_leave_status(self, i, n):
        return self.execute_query("UPDATE leaves SET status = %s WHERE leave_id = %s", (n, i))

    def get_employee_leave_credits(self, e):
        r = self.fetch_all("SELECT leave_credits FROM employees WHERE employeeno = %s", (e,)); return r[0][
            0] if r else 0

    def update_employee_leave_credits(self, e, n):
        return self.execute_query("UPDATE employees SET leave_credits = %s WHERE employeeno = %s", (n, e))

    def add_document(self, e, d, f):
        return self.execute_query("INSERT INTO documents (employeeno, doc_name, file_path) VALUES (%s, %s, %s)",
                                  (e, d, f))

    def get_documents_for_employee(self, e):
        return self.fetch_all(
            "SELECT doc_id, doc_name, file_path FROM documents WHERE employeeno = %s ORDER BY doc_name", (e,))

    def delete_document(self, i):
        return self.execute_query("DELETE FROM documents WHERE doc_id = %s", (i,))

    def get_dashboard_stats(self):
        stats = {}
        stats['total_employees'] = (
                    self.fetch_all("SELECT COUNT(*) FROM employees WHERE date_resigned IS NULL")[0][0] or 0)
        stats['hired_this_month'] = (self.fetch_all(
            "SELECT COUNT(*) FROM employees WHERE date_part('month', date_hired) = date_part('month', CURRENT_DATE) AND date_part('year', date_hired) = date_part('year', CURRENT_DATE)")[
                                         0][0] or 0)
        stats['upcoming_endo'] = (self.fetch_all(
            "SELECT COUNT(*) FROM employees WHERE date_endo BETWEEN CURRENT_DATE AND CURRENT_DATE + INTERVAL '30 days'")[
                                      0][0] or 0)
        return stats

    def get_upcoming_endos(self, d=30):
        return self.fetch_all(
            f"SELECT name, date_endo FROM employees WHERE date_endo BETWEEN CURRENT_DATE AND CURRENT_DATE + INTERVAL '{d} days' ORDER BY date_endo")

    def get_pending_leave_count(self):
        r = self.fetch_all("SELECT COUNT(*) FROM leaves WHERE status = 'Pending'"); return r[0][0] if r else 0

    def get_all_employees_for_report(self):
        return self.fetch_all(
            "SELECT name, position, email_add, tel_no, date_hired FROM employees WHERE date_resigned IS NULL ORDER BY name")

    def get_leave_balances_for_report(self):
        return self.fetch_all(
            "SELECT name, position, leave_credits FROM employees WHERE date_resigned IS NULL ORDER BY name")

    def close(self):
        if self.cursor: self.cursor.close()
        if self.conn: self.conn.close()


# =============================================================================
# 3. LOGIN DIALOG
# =============================================================================
class LoginDialog(QDialog):
    def __init__(self, db_conn, parent=None):
        super().__init__(parent)
        self.db = db_conn;
        self.user_role = None
        self.setWindowTitle("HRMS Login");
        self.setModal(True);
        self.setStyleSheet(MATERIAL_STYLESHEET)
        layout = QVBoxLayout(self)
        form_group = QGroupBox("Please Log In");
        form_layout = QFormLayout(form_group)
        self.username_input = QLineEdit();
        self.password_input = QLineEdit()
        self.password_input.setEchoMode(QLineEdit.EchoMode.Password)
        form_layout.addRow("Username:", self.username_input);
        form_layout.addRow("Password:", self.password_input)
        layout.addWidget(form_group)
        button_box = QDialogButtonBox(QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        button_box.accepted.connect(self.handle_login);
        button_box.rejected.connect(self.reject)
        layout.addWidget(button_box)

    def handle_login(self):
        role = self.db.check_password(self.username_input.text(), self.password_input.text())
        if role:
            self.user_role = role; self.accept()
        else:
            QMessageBox.warning(self, "Login Failed", "Invalid username or password.")


# =============================================================================
# 4. UI TABS (WITH SCROLLAREA FIX)
# =============================================================================
class MplCanvas(FigureCanvas):
    # FIXED: Changed parameter names to be descriptive keywords for clarity and to fix the TypeError.
    def __init__(self, parent=None, width=5, height=4, dpi=100):
        self.fig = Figure(figsize=(width, height), dpi=dpi, facecolor='#f5f5f5')
        self.axes = self.fig.add_subplot(111)
        super(MplCanvas, self).__init__(self.fig)


class DashboardTab(QWidget):
    def __init__(self, db_conn):
        super().__init__(); self.db = db_conn; self.init_ui(); self.refresh_data()

    def init_ui(self):
        layout = QVBoxLayout(self);
        title = QLabel("HRMS Dashboard");
        title.setFont(QFont("Segoe UI", 20, QFont.Weight.Bold));
        title.setAlignment(Qt.AlignmentFlag.AlignCenter);
        title.setStyleSheet("color: #3f51b5; padding-bottom: 10px;");
        layout.addWidget(title)
        self.canvas = MplCanvas(self, width=8, height=6, dpi=100);
        layout.addWidget(self.canvas);
        self.configure_plot_style()

    def configure_plot_style(self):
        self.canvas.fig.patch.set_facecolor('#f5f5f5');
        self.canvas.axes.set_facecolor('#ffffff');
        self.canvas.axes.spines['top'].set_visible(False);
        self.canvas.axes.spines['right'].set_visible(False);
        self.canvas.axes.spines['left'].set_color('#bdbdbd');
        self.canvas.axes.spines['bottom'].set_color('#bdbdbd')
        self.canvas.axes.tick_params(axis='x', colors='#424242');
        self.canvas.axes.tick_params(axis='y', colors='#424242');
        self.canvas.axes.yaxis.label.set_color('#424242');
        self.canvas.axes.title.set_color('#424242')

    def refresh_data(self):
        if not self.db or not self.db.conn: return
        stats = self.db.get_dashboard_stats();
        categories = ['Total Active', 'Hired This Month', 'Upcoming Endo'];
        values = [stats.get(k, 0) for k in ['total_employees', 'hired_this_month', 'upcoming_endo']]
        self.canvas.axes.clear();
        self.configure_plot_style();
        bars = self.canvas.axes.bar(categories, values, color=['#3f51b5', '#17a2b8', '#ffc107'])
        self.canvas.axes.set_title('Live Employee Statistics', fontsize=14, fontweight='bold');
        self.canvas.axes.set_ylabel('Count', fontsize=10);
        self.canvas.axes.set_ylim(0, max(values) * 1.2 + 1 if values else 1)
        for bar in bars: yval = bar.get_height(); self.canvas.axes.text(bar.get_x() + bar.get_width() / 2.0, yval + 0.1,
                                                                        int(yval), ha='center', va='bottom',
                                                                        color='#212121')
        self.canvas.draw()


class EmployeeTab(QWidget):
    def __init__(self, db_conn):
        super().__init__();
        self.db = db_conn;
        self.current_employee_no = None
        self.field_names = ['employeeno', 'name', 'date_hired', 'date_regular', 'date_endo', 'position', 'promoted_to',
                            'date_effectivity', 'address', 'tel_no', 'birth_date', 'email_add', 'sss_account',
                            'phic_account', 'tin_no', 'pag_ibig', 'age', 'date_resigned', 'memo_notif', 'leave_date',
                            'reason_for_leave', 'medical_status', 'medical_year', 'person_in_case', 'emergency_tel',
                            'relationship']
        self.init_ui();
        self.load_employee_data()

    def init_ui(self):
        main_layout = QHBoxLayout(self);
        left_side_widget = QWidget();
        left_layout = QVBoxLayout(left_side_widget)
        self.details_group = QGroupBox("Employee Details");
        self.details_layout = QVBoxLayout(self.details_group);
        left_layout.addWidget(self.details_group)
        self.inner_tabs = QTabWidget();
        self.details_layout.addWidget(self.inner_tabs)

        # ScrollArea for the long form
        scroll_area = QScrollArea();
        scroll_area.setWidgetResizable(True)
        scroll_content_widget = QWidget()
        form_layout = QFormLayout(scroll_content_widget)
        self.fields = {}
        for field in self.field_names:
            widget = QDateEdit(calendarPopup=True) if 'date' in field else QLineEdit()
            if isinstance(widget, QDateEdit): widget.setSpecialValueText(" "); widget.setDate(QDate(2000, 1, 1))
            self.fields[field] = widget
            form_layout.addRow(field.replace('_', ' ').title() + ":", widget)
        scroll_area.setWidget(scroll_content_widget)
        self.inner_tabs.addTab(scroll_area, "Personal Info")

        docs_widget = QWidget();
        docs_layout = QVBoxLayout(docs_widget);
        self.docs_table = QTableWidget();
        self.docs_table.setColumnCount(2);
        self.docs_table.setHorizontalHeaderLabels(["ID", "Document Name"])
        self.docs_table.setColumnHidden(0, True);
        self.docs_table.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch);
        docs_layout.addWidget(self.docs_table)
        doc_btn_layout = QHBoxLayout();
        self.add_doc_btn = QPushButton("Add");
        self.view_doc_btn = QPushButton("View");
        self.del_doc_btn = QPushButton("Delete")
        doc_btn_layout.addWidget(self.add_doc_btn);
        doc_btn_layout.addWidget(self.view_doc_btn);
        doc_btn_layout.addWidget(self.del_doc_btn);
        docs_layout.addLayout(doc_btn_layout)
        self.inner_tabs.addTab(docs_widget, "Documents");
        self.add_doc_btn.clicked.connect(self.add_document);
        self.view_doc_btn.clicked.connect(self.view_document);
        self.del_doc_btn.clicked.connect(self.delete_document)

        button_layout = QHBoxLayout();
        self.add_btn = QPushButton("Add");
        self.update_btn = QPushButton("Update");
        self.delete_btn = QPushButton("Delete");
        self.clear_btn = QPushButton("Clear")
        self.clear_btn.setObjectName("clear_button");
        button_layout.addWidget(self.add_btn);
        button_layout.addWidget(self.update_btn);
        button_layout.addWidget(self.delete_btn);
        button_layout.addWidget(self.clear_btn)
        left_layout.addLayout(button_layout);
        self.add_btn.clicked.connect(self.add_employee);
        self.update_btn.clicked.connect(self.update_employee);
        self.delete_btn.clicked.connect(self.delete_employee);
        self.clear_btn.clicked.connect(self.clear_form)
        main_layout.addWidget(left_side_widget, 1)

        self.table = QTableWidget();
        self.table.setColumnCount(5);
        self.table.setHorizontalHeaderLabels(["Employee No", "Name", "Position", "Email", "Status"]);
        self.table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows);
        self.table.verticalHeader().setVisible(False);
        self.table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch)
        self.table.itemSelectionChanged.connect(self.populate_form_from_table);
        main_layout.addWidget(self.table, 2)

    def _get_form_data(self):
        data = {};
        for f, w in self.fields.items(): data[f] = w.text() or None if isinstance(w, QLineEdit) else w.date().toString(
            "yyyy-MM-dd") if w.date() > QDate(2000, 1, 1) else None
        return data

    def add_employee(self):
        d = self._get_form_data();
        if not d.get('employeeno') or not d.get('name'): QMessageBox.warning(self, "Input Error",
                                                                             "Employee No and Name are required."); return
        c = [k for k, v in d.items() if v];
        v = [v for v in d.values() if v];
        q = f"INSERT INTO employees ({', '.join(c)}) VALUES ({', '.join(['%s'] * len(v))})"
        if self.db.execute_query(q, v): QMessageBox.information(self, "Success", "Employee added."); self.refresh_data()

    def update_employee(self):
        d = self._get_form_data();
        e = d.get('employeeno')
        if not e: QMessageBox.warning(self, "Selection Error", "Please select an employee to update."); return
        u = {k: v for k, v in d.items() if k != 'employeeno'};
        s = ", ".join([f"{k} = %s" for k in u.keys()]);
        p = list(u.values()) + [e]
        q = f"UPDATE employees SET {s} WHERE employeeno = %s"
        if self.db.execute_query(q, p): QMessageBox.information(self, "Success",
                                                                "Employee updated."); self.refresh_data()

    def delete_employee(self):
        e = self.fields['employeeno'].text();
        if not e: return
        if QMessageBox.question(self, "Confirm", "Delete this employee?") == QMessageBox.StandardButton.Yes:
            if self.db.execute_query("DELETE FROM employees WHERE employeeno = %s", (e,)): QMessageBox.information(self,
                                                                                                                   "Success",
                                                                                                                   "Employee deleted."); self.refresh_data()

    def load_employee_data(self):
        employees = self.db.get_all_employees();
        self.table.setRowCount(len(employees))
        for row, data in enumerate(employees):
            status = "Active"
            if data[self.field_names.index('date_resigned')]:
                status = "Resigned"
            elif data[self.field_names.index('date_endo')] and data[
                self.field_names.index('date_endo')] < datetime.now().date():
                status = "End of Contract"
            self.table.setItem(row, 0, QTableWidgetItem(str(data[0])));
            self.table.setItem(row, 1, QTableWidgetItem(str(data[1])))
            self.table.setItem(row, 2, QTableWidgetItem(str(data[self.field_names.index('position')] or '')));
            self.table.setItem(row, 3, QTableWidgetItem(str(data[self.field_names.index('email_add')] or '')))
            self.table.setItem(row, 4, QTableWidgetItem(status));
            self.table.item(row, 0).setData(Qt.ItemDataRole.UserRole, data)
        self.clear_form()

    def populate_form_from_table(self):
        selected = self.table.selectedItems()
        if not selected: self.current_employee_no = None; self.docs_table.setRowCount(0); return
        data = selected[0].data(Qt.ItemDataRole.UserRole);
        self.current_employee_no = data[0]
        for i, field_name in enumerate(self.field_names):
            widget = self.fields[field_name];
            value = data[i]
            if isinstance(widget, QLineEdit):
                widget.setText(str(value or ''))
            elif isinstance(widget, QDateEdit):
                widget.setDate(QDate.fromString(str(value), "yyyy-MM-dd") if value else QDate(2000, 1, 1))
        self.load_documents_for_employee()

    def clear_form(self):
        for w in self.fields.values():
            if isinstance(w, QLineEdit):
                w.clear()
            elif isinstance(w, QDateEdit):
                w.setDate(QDate(2000, 1, 1))
        self.current_employee_no = None;
        self.docs_table.setRowCount(0);
        self.table.clearSelection()

    def refresh_data(self):
        self.load_employee_data()

    def load_documents_for_employee(self):
        self.docs_table.setRowCount(0)
        if not self.current_employee_no: return
        documents = self.db.get_documents_for_employee(self.current_employee_no)
        self.docs_table.setRowCount(len(documents))
        for row, doc in enumerate(documents):
            doc_id, doc_name, file_path = doc
            self.docs_table.setItem(row, 0, QTableWidgetItem(str(doc_id)));
            self.docs_table.setItem(row, 1, QTableWidgetItem(doc_name))
            self.docs_table.item(row, 0).setData(Qt.ItemDataRole.UserRole, file_path)

    def add_document(self):
        if not self.current_employee_no: QMessageBox.warning(self, "No Employee Selected",
                                                             "Please select an employee first."); return
        file_name, _ = QFileDialog.getOpenFileName(self, "Select Document");
        if not file_name: return
        doc_name, ok = QInputDialog.getText(self, "Document Name", "Enter a name for this document:")
        if not ok or not doc_name: return
        try:
            emp_doc_dir = os.path.join(DOCUMENTS_BASE_DIR, self.current_employee_no);
            os.makedirs(emp_doc_dir, exist_ok=True)
            new_path = os.path.join(emp_doc_dir, os.path.basename(file_name));
            shutil.copy(file_name, new_path)
            if self.db.add_document(self.current_employee_no, doc_name, new_path):
                self.load_documents_for_employee()
            else:
                os.remove(new_path)
        except Exception as e:
            QMessageBox.critical(self, "File Error", f"Could not upload file: {e}")

    def view_document(self):
        selected = self.docs_table.selectedItems();
        if not selected: return
        file_path = selected[0].data(Qt.ItemDataRole.UserRole)
        if os.path.exists(file_path):
            QDesktopServices.openUrl(QUrl.fromLocalFile(file_path))
        else:
            QMessageBox.warning(self, "File Not Found", "The document could not be found.")

    def delete_document(self):
        selected = self.docs_table.selectedItems();
        if not selected: return
        doc_id = int(self.docs_table.item(selected[0].row(), 0).text());
        file_path = selected[0].data(Qt.ItemDataRole.UserRole)
        if QMessageBox.question(self, "Confirm", "Delete this document?") == QMessageBox.StandardButton.Yes:
            if self.db.delete_document(doc_id):
                if os.path.exists(file_path): os.remove(file_path)
                self.load_documents_for_employee()


class LeaveTab(QWidget):
    def __init__(self, db_conn):
        super().__init__(); self.db = db_conn; self.init_ui(); self.refresh_data()

    def init_ui(self):
        main_layout = QHBoxLayout(self);
        apply_group = QGroupBox("Apply for Leave");
        apply_layout = QFormLayout(apply_group)
        self.apply_emp_no = QLineEdit();
        self.apply_leave_type = QComboBox();
        self.apply_leave_type.addItems(["Vacation", "Sick", "Emergency", "Unpaid"])
        self.apply_start_date = QDateEdit(calendarPopup=True, date=QDate.currentDate());
        self.apply_end_date = QDateEdit(calendarPopup=True, date=QDate.currentDate())
        self.apply_reason = QTextEdit();
        self.apply_reason.setFixedHeight(80);
        self.apply_button = QPushButton("Submit Application")
        self.apply_button.clicked.connect(self.submit_leave_application);
        self.leave_credits_label = QLabel("Available Credits: <b>N/A</b>")
        self.apply_emp_no.editingFinished.connect(self.update_leave_credits_display);
        apply_layout.addRow("Employee No*:", self.apply_emp_no)
        apply_layout.addRow("Available Credits:", self.leave_credits_label);
        apply_layout.addRow("Leave Type:", self.apply_leave_type)
        apply_layout.addRow("Start Date:", self.apply_start_date);
        apply_layout.addRow("End Date:", self.apply_end_date)
        apply_layout.addRow("Reason:", self.apply_reason);
        apply_layout.addRow(self.apply_button)
        manager_group = QGroupBox("Pending Leave Requests");
        manager_layout = QVBoxLayout(manager_group)
        self.requests_table = QTableWidget();
        self.requests_table.setColumnCount(7);
        self.requests_table.setHorizontalHeaderLabels(["ID", "Emp No", "Name", "Type", "Start", "End", "Reason"])
        self.requests_table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows);
        self.requests_table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.requests_table.horizontalHeader().setSectionResizeMode(QHeaderView.ResizeMode.Stretch);
        self.requests_table.setColumnHidden(0, True)
        manager_layout.addWidget(self.requests_table)
        button_layout = QHBoxLayout();
        self.approve_button = QPushButton("Approve");
        self.reject_button = QPushButton("Reject")
        self.approve_button.clicked.connect(self.approve_request);
        self.reject_button.clicked.connect(self.reject_request)
        button_layout.addStretch();
        button_layout.addWidget(self.approve_button);
        button_layout.addWidget(self.reject_button)
        manager_layout.addLayout(button_layout);
        main_layout.addWidget(apply_group, 1);
        main_layout.addWidget(manager_group, 2)

    def update_leave_credits_display(self):
        emp_no = self.apply_emp_no.text();
        credits = self.db.get_employee_leave_credits(emp_no) if emp_no else 0
        self.leave_credits_label.setText(f"Available Credits: <b>{credits or 0:.2f}</b>")

    def submit_leave_application(self):
        emp_no = self.apply_emp_no.text();
        start_date = self.apply_start_date.date()
        if not emp_no or start_date > self.apply_end_date.date(): QMessageBox.warning(self, "Input Error",
                                                                                      "Employee No is required and start date cannot be after end date."); return
        leave_duration = start_date.daysTo(self.apply_end_date.date()) + 1;
        current_credits = self.db.get_employee_leave_credits(emp_no)
        if self.apply_leave_type.currentText() != "Unpaid" and leave_duration > current_credits: QMessageBox.warning(
            self, "Insufficient Credits",
            f"Requesting {leave_duration} days with only {current_credits} credits."); return
        if self.db.add_leave_request(emp_no, self.apply_leave_type.currentText(), start_date.toString("yyyy-MM-dd"),
                                     self.apply_end_date.date().toString("yyyy-MM-dd"),
                                     self.apply_reason.toPlainText()):
            QMessageBox.information(self, "Success", "Application submitted.");
            self.refresh_data();
            self.apply_emp_no.clear();
            self.apply_reason.clear();
            self.leave_credits_label.setText("Available Credits: <b>N/A</b>")

    def load_pending_requests(self):
        requests = self.db.get_leaves_by_status("Pending");
        self.requests_table.setRowCount(len(requests))
        for row, req in enumerate(requests):
            leave_id, emp_no, name, leave_type, start, end, reason = req[0], req[1], req[2], req[3], req[4], req[5], \
            req[6]
            self.requests_table.setItem(row, 0, QTableWidgetItem(str(leave_id)))
            self.requests_table.setItem(row, 1, QTableWidgetItem(str(emp_no)))
            self.requests_table.setItem(row, 2, QTableWidgetItem(str(name)))
            self.requests_table.setItem(row, 3, QTableWidgetItem(str(leave_type)))
            self.requests_table.setItem(row, 4, QTableWidgetItem(start.strftime('%Y-%m-%d')))
            self.requests_table.setItem(row, 5, QTableWidgetItem(end.strftime('%Y-%m-%d')))
            self.requests_table.setItem(row, 6, QTableWidgetItem(str(reason)))

    def process_request(self, new_status):
        selected = self.requests_table.selectedItems();
        if not selected: return
        row = selected[0].row();
        leave_id = int(self.requests_table.item(row, 0).text())
        if self.db.update_leave_status(leave_id, new_status):
            if new_status == 'Approved' and self.requests_table.item(row, 3).text() != 'Unpaid':
                emp_no = self.requests_table.item(row, 1).text();
                start_date = QDate.fromString(self.requests_table.item(row, 4).text(), "yyyy-MM-dd");
                end_date = QDate.fromString(self.requests_table.item(row, 5).text(), "yyyy-MM-dd")
                duration = start_date.daysTo(end_date) + 1;
                current_credits = self.db.get_employee_leave_credits(emp_no)
                self.db.update_employee_leave_credits(emp_no, current_credits - duration)
            self.refresh_data()

    def approve_request(self):
        self.process_request("Approved")

    def reject_request(self):
        self.process_request("Rejected")

    def refresh_data(self):
        self.load_pending_requests()


class ReportsTab(QWidget):
    def __init__(self, db_conn):
        super().__init__(); self.db = db_conn; self.init_ui()

    def init_ui(self):
        layout = QVBoxLayout(self);
        layout.setAlignment(Qt.AlignmentFlag.AlignTop);
        group = QGroupBox("Generate Reports");
        group_layout = QVBoxLayout(group);
        layout.addWidget(group)
        self.pdf_btn = QPushButton("Generate Employee Directory (PDF)");
        self.excel_btn = QPushButton("Generate Leave Balance Report (Excel)");
        self.pdf_btn.clicked.connect(self.generate_pdf_report);
        self.excel_btn.clicked.connect(self.generate_excel_report)
        group_layout.addWidget(self.pdf_btn);
        group_layout.addWidget(self.excel_btn);
        group_layout.addStretch()

    def generate_pdf_report(self):
        file_path, _ = QFileDialog.getSaveFileName(self, "Save PDF Report", "Employee_Directory.pdf",
                                                   "PDF Files (*.pdf)");
        if not file_path: return
        data = self.db.get_all_employees_for_report();
        if not data: return
        doc = SimpleDocTemplate(file_path, pagesize=(11 * inch, 8.5 * inch));
        story = [Paragraph("Employee Directory", getSampleStyleSheet()['h1']), Spacer(1, 0.2 * inch)]
        header = ["Name", "Position", "Email", "Phone", "Date Hired"];
        table_data = [header] + [[str(item) if item else '' for item in row] for row in data]
        t = Table(table_data, colWidths=[2 * inch, 2 * inch, 2.5 * inch, 1.5 * inch, 1.5 * inch])
        t.setStyle(TableStyle([('BACKGROUND', (0, 0), (-1, 0), colors.HexColor('#3f51b5')),
                               ('TEXTCOLOR', (0, 0), (-1, 0), colors.whitesmoke), ('ALIGN', (0, 0), (-1, -1), 'CENTER'),
                               ('FONTNAME', (0, 0), (-1, 0), 'Helvetica-Bold'), ('BOTTOMPADDING', (0, 0), (-1, 0), 12),
                               ('BACKGROUND', (0, 1), (-1, -1), colors.HexColor('#E8EAF6')),
                               ('GRID', (0, 0), (-1, -1), 1, colors.black)]))
        story.append(t);
        doc.build(story);
        QMessageBox.information(self, "Success", f"Report saved to {file_path}")

    def generate_excel_report(self):
        file_path, _ = QFileDialog.getSaveFileName(self, "Save Excel Report", "Leave_Balances.xlsx",
                                                   "Excel Files (*.xlsx)");
        if not file_path: return
        data = self.db.get_leave_balances_for_report();
        if not data: return
        wb = Workbook();
        ws = wb.active;
        ws.title = "Leave Balances";
        header = ["Employee Name", "Position", "Available Leave Credits"];
        ws.append(header)
        header_font = Font(bold=True, color="FFFFFF");
        header_fill = PatternFill(start_color="3f51b5", end_color="3f51b5", fill_type="solid")
        for cell in ws[1]: cell.font = header_font; cell.fill = header_fill; cell.alignment = Alignment(
            horizontal='center')
        for row_data in data: ws.append(list(row_data))
        for col in ws.columns: max_length = max((len(str(cell.value)) for cell in col if cell.value), default=0);
        ws.column_dimensions[col[0].column_letter].width = max_length + 2
        wb.save(file_path);
        QMessageBox.information(self, "Success", f"Report saved to {file_path}")

    def refresh_data(self):
        pass


# =============================================================================
# 5. MAIN APPLICATION WINDOW
# =============================================================================
class MainWindow(QMainWindow):
    def __init__(self, db_conn, user_role):
        super().__init__();
        self.db = db_conn;
        self.user_role = user_role
        self.setWindowTitle(f"HRMS - Logged in as: {self.user_role}");
        self.setGeometry(100, 100, 1366, 768)
        self.tabs = QTabWidget();
        self.setCentralWidget(self.tabs)
        self.dashboard_tab = DashboardTab(self.db);
        self.employee_tab = EmployeeTab(self.db);
        self.leave_tab = LeaveTab(self.db);
        self.reports_tab = ReportsTab(self.db)
        self.tabs.addTab(self.dashboard_tab, "📊 Dashboard");
        self.tabs.addTab(self.employee_tab, "👥 Employee Management");
        self.tabs.addTab(self.leave_tab, "📅 Leave Management");
        self.tabs.addTab(self.reports_tab, "📋 Reports")
        self.tabs.currentChanged.connect(self.on_tab_change);
        self.apply_permissions()
        if self.user_role == 'Admin': self.show_startup_notifications()

    def apply_permissions(self):
        if self.user_role == 'Admin': return
        # Apply read-only permissions for 'User' role
        self.employee_tab.add_btn.setEnabled(False);
        self.employee_tab.update_btn.setEnabled(False);
        self.employee_tab.delete_btn.setEnabled(False)
        self.employee_tab.add_doc_btn.setEnabled(False);
        self.employee_tab.del_doc_btn.setEnabled(False)
        self.leave_tab.approve_button.setEnabled(False);
        self.leave_tab.reject_button.setEnabled(False)
        self.reports_tab.setEnabled(False);
        self.tabs.setTabToolTip(self.tabs.indexOf(self.reports_tab), "Admin access required")

    def on_tab_change(self, index):
        widget = self.tabs.widget(index);
        if hasattr(widget, 'refresh_data'): widget.refresh_data()

    def show_startup_notifications(self):
        upcoming_endos = self.db.get_upcoming_endos();
        pending_leaves = self.db.get_pending_leave_count();
        message = ""
        if upcoming_endos: message += "<b>Upcoming Contract End Dates (Next 30 Days):</b>\n";
        for name, date_endo in upcoming_endos: message += f"  - {name} on {date_endo.strftime('%Y-%m-%d')}\n"
        message += "\n"
        if pending_leaves > 0: message += f"<b>Pending Actions:</b>\n  - {pending_leaves} leave request(s) are awaiting approval.\n"
        if message: QMessageBox.information(self, "Notifications", message)


# =============================================================================
# 6. APPLICATION EXECUTION
# =============================================================================
def main():
    if not os.path.exists(DOCUMENTS_BASE_DIR): os.makedirs(DOCUMENTS_BASE_DIR)
    app = QApplication(sys.argv)
    app.setStyleSheet(MATERIAL_STYLESHEET)

    db = Database()
    if not db.create_database_if_not_exists() or not db.connect_to_hrms_db():
        QMessageBox.critical(None, "Fatal Error",
                             "Could not establish database connection. The application will now close.")
        sys.exit(1)
    db.create_tables_if_not_exists()

    login_dialog = LoginDialog(db)
    if login_dialog.exec() == QDialog.DialogCode.Accepted:
        window = MainWindow(db, login_dialog.user_role);
        window.show()
        try:
            exit_code = app.exec()
        finally:
            db.close(); sys.exit(exit_code)
    else:
        db.close();
        sys.exit(0)


if __name__ == '__main__':
    main()