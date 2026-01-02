#!/usr/bin/env python3
import sys, os, subprocess
from PyQt6.QtWidgets import (
    QApplication, QWidget, QLabel, QLineEdit, QPushButton, QVBoxLayout,
    QFormLayout, QGroupBox, QMessageBox, QHBoxLayout,
    QListWidget, QListWidgetItem, QFileDialog, QMenuBar
)
from PyQt6.QtGui import QFont, QAction
from PyQt6.QtCore import Qt
from docx import Document
from openpyxl import Workbook

# ================= COMMAND STACK =================
class Command:
    def undo(self): pass
    def redo(self): pass

class AddRowCommand(Command):
    def __init__(self, table, values):
        self.table = table
        self.values = values

    def redo(self):
        row = self.table.add_row().cells
        for i, v in enumerate(self.values):
            row[i].text = v

    def undo(self):
        self.table._tbl.remove(self.table.rows[-1]._tr)

# ================= MAIN APP =================
class WordTableApp(QWidget):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Word Table Manager Pro")
        self.setMinimumSize(800, 700)

        self.doc = None
        self.table = None
        self.entries = []
        self.file_path = ""
        self.dark_mode = False
        self.selected_row_index = None
        self.undo_stack = []
        self.redo_stack = []

        self.init_ui()

    # ================= UI =================
    def init_ui(self):
        self.main_layout = QVBoxLayout(self)
        self.create_menu_bar()

        header = QLabel("Word Table Manager")
        header.setFont(QFont("San Francisco", 18, QFont.Weight.Bold))
        self.main_layout.addWidget(header)

        # -------- Step 1 --------
        file_group = QGroupBox("Step 1: Document Setup")
        file_layout = QFormLayout()
        self.file_entry = QLineEdit()
        self.header_entry = QLineEdit()
        open_btn = QPushButton("Open Existing Word File")
        open_btn.clicked.connect(self.open_existing_doc)
        file_layout.addRow("File Name:", self.file_entry)
        file_layout.addRow("Document Header:", self.header_entry)
        file_layout.addRow(open_btn)
        file_group.setLayout(file_layout)

        # -------- Step 2 --------
        table_group = QGroupBox("Step 2: Create Table")
        table_layout = QFormLayout()
        self.headings_entry = QLineEdit()
        create_btn = QPushButton("Create New Table")
        create_btn.clicked.connect(self.create_table)
        table_layout.addRow("Headings (comma separated):", self.headings_entry)
        table_layout.addRow(create_btn)
        table_group.setLayout(table_layout)

        # -------- Step 3 --------
        data_group = QGroupBox("Step 3: Row Editor")
        data_layout = QHBoxLayout()

        # Row list
        self.row_list = QListWidget()
        self.row_list.itemClicked.connect(self.load_row_for_edit)

        # Form
        form_container = QVBoxLayout()
        self.form_layout = QFormLayout()
        form_container.addLayout(self.form_layout)

        self.add_btn = QPushButton("Add Row")
        self.add_btn.clicked.connect(self.add_row)
        self.add_btn.setEnabled(False)

        self.update_btn = QPushButton("Update Selected Row")
        self.update_btn.clicked.connect(self.update_row)
        self.update_btn.setEnabled(False)

        self.save_btn = QPushButton("Save & Open")
        self.save_btn.clicked.connect(self.save_and_open)
        self.save_btn.setEnabled(False)

        self.export_excel_btn = QPushButton("Export to Excel")
        self.export_excel_btn.clicked.connect(self.export_excel)
        self.export_excel_btn.setEnabled(False)

        # Add buttons to layout
        for btn in [self.add_btn, self.update_btn, self.save_btn, self.export_excel_btn]:
            form_container.addWidget(btn)

        data_layout.addWidget(self.row_list, 1)
        data_layout.addLayout(form_container, 2)
        data_group.setLayout(data_layout)

        self.main_layout.addWidget(file_group)
        self.main_layout.addWidget(table_group)
        self.main_layout.addWidget(data_group)

    # ================= MENU =================
    def create_menu_bar(self):
        menubar = QMenuBar(self)

        file_menu = menubar.addMenu("File")
        new_action = QAction("New", self, shortcut="Ctrl+N")
        new_action.triggered.connect(self.new_document)
        open_action = QAction("Open", self, shortcut="Ctrl+O")
        open_action.triggered.connect(self.open_existing_doc)
        save_action = QAction("Save", self, shortcut="Ctrl+S")
        save_action.triggered.connect(self.save_document)
        exit_action = QAction("Exit", self, shortcut="Ctrl+Q")
        exit_action.triggered.connect(self.close)
        file_menu.addActions([new_action, open_action, save_action, exit_action])

        edit_menu = menubar.addMenu("Edit")
        undo_action = QAction("Undo", self, shortcut="Ctrl+Z")
        undo_action.triggered.connect(self.undo)
        redo_action = QAction("Redo", self, shortcut="Ctrl+Y")
        redo_action.triggered.connect(self.redo)
        edit_menu.addActions([undo_action, redo_action])

        view_menu = menubar.addMenu("View")
        dark_action = QAction("Toggle Dark Mode", self, shortcut="Ctrl+D")
        dark_action.triggered.connect(self.toggle_theme)
        view_menu.addAction(dark_action)

        help_menu = menubar.addMenu("Help")
        about_action = QAction("About", self)
        about_action.triggered.connect(lambda:
            QMessageBox.information(self, "About", "Word Table Manager Pro\nCreated by Sarim")
        )
        help_menu.addAction(about_action)

        self.main_layout.setMenuBar(menubar)

    # ================= LOGIC =================
    def new_document(self):
        self.doc = None
        self.table = None
        self.file_path = ""
        self.row_list.clear()
        self.clear_form()
        self.undo_stack.clear()
        self.redo_stack.clear()

    def create_table(self):
        filename = self.file_entry.text().strip()
        header = self.header_entry.text().strip()
        headings = [h.strip() for h in self.headings_entry.text().split(",") if h.strip()]

        if not filename or not header or not headings:
            QMessageBox.warning(self, "Error", "All fields required")
            return

        self.file_path = os.path.join(os.getcwd(), filename + ".docx")
        self.doc = Document()
        self.doc.add_heading(header, level=1)

        self.table = self.doc.add_table(rows=1, cols=len(headings))
        self.table.style = "Table Grid"
        for i, h in enumerate(headings):
            self.table.rows[0].cells[i].text = h

        self.doc.save(self.file_path)
        self.build_form(headings)
        self.refresh_row_list()
        self.add_btn.setEnabled(True)
        self.save_btn.setEnabled(True)
        self.export_excel_btn.setEnabled(True)

    def open_existing_doc(self):
        path, _ = QFileDialog.getOpenFileName(self, "Open Word File", "", "*.docx")
        if not path:
            return
        self.doc = Document(path)
        self.file_path = path
        if not self.doc.tables:
            QMessageBox.warning(self, "Error", "No table found")
            return
        self.table = self.doc.tables[0]
        headers = [c.text for c in self.table.rows[0].cells]
        self.build_form(headers)
        self.refresh_row_list()
        self.add_btn.setEnabled(True)
        self.save_btn.setEnabled(True)
        self.export_excel_btn.setEnabled(True)

    # ================= FORM =================
    def build_form(self, headers):
        self.clear_form()
        self.entries = []
        for h in headers:
            e = QLineEdit()
            self.form_layout.addRow(h + ":", e)
            self.entries.append(e)

    def clear_form(self):
        while self.form_layout.count():
            self.form_layout.takeAt(0).widget().deleteLater()

    def refresh_row_list(self):
        self.row_list.clear()
        for i in range(1, len(self.table.rows)):
            self.row_list.addItem(QListWidgetItem(f"Row {i}"))

    def load_row_for_edit(self, item):
        index = self.row_list.row(item) + 1
        self.selected_row_index = index
        for i, cell in enumerate(self.table.rows[index].cells):
            self.entries[i].setText(cell.text)
        self.update_btn.setEnabled(True)

    # ================= ROW HANDLERS =================
    def add_row(self):
        values = [e.text() or " " for e in self.entries]
        cmd = AddRowCommand(self.table, values)
        cmd.redo()
        self.undo_stack.append(cmd)
        self.redo_stack.clear()
        self.refresh_row_list()
        self.doc.save(self.file_path)
        for e in self.entries: e.clear()

    def update_row(self):
        if self.selected_row_index is None: return
        row = self.table.rows[self.selected_row_index].cells
        for i, e in enumerate(self.entries):
            row[i].text = e.text()
        self.doc.save(self.file_path)
        QMessageBox.information(self, "Updated", "Row updated successfully")

    # ================= UNDO / REDO =================
    def undo(self):
        if not self.undo_stack: return
        cmd = self.undo_stack.pop()
        cmd.undo()
        self.redo_stack.append(cmd)
        self.refresh_row_list()
        self.doc.save(self.file_path)

    def redo(self):
        if not self.redo_stack: return
        cmd = self.redo_stack.pop()
        cmd.redo()
        self.undo_stack.append(cmd)
        self.refresh_row_list()
        self.doc.save(self.file_path)

    # ================= SAVE / EXPORT =================
    def save_document(self):
        if self.doc:
            self.doc.save(self.file_path)
            QMessageBox.information(self, "Saved", f"Document saved as {self.file_path}")

    def save_and_open(self):
        self.save_document()
        try:
            if sys.platform.startswith("linux"):
                subprocess.run(["xdg-open", self.file_path])
            elif sys.platform.startswith("win"):
                os.startfile(self.file_path)
        except Exception as e:
            print(f"Could not open file: {e}")

    def export_excel(self):
        if not self.table: return
        wb = Workbook()
        ws = wb.active
        for row in self.table.rows:
            ws.append([c.text for c in row.cells])
        wb.save("export.xlsx")
        QMessageBox.information(self, "Exported", "Exported to export.xlsx")

    # ================= THEME =================
    def toggle_theme(self):
        if not self.dark_mode:
            self.setStyleSheet("background:#2b2b2b;color:white;")
        else:
            self.setStyleSheet("")
        self.dark_mode = not self.dark_mode

# ================= RUN =================
if __name__ == "__main__":
    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    window = WordTableApp()
    window.show()
    sys.exit(app.exec())
