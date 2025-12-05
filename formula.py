import sys
import os
import datetime
import openpyxl
from dbfread import DBF

from PyQt6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout, QLabel,
    QPushButton, QDateEdit, QMessageBox, QFileDialog
)
from PyQt6.QtGui import QAction
from PyQt6.QtCore import QDate

# --- Configuration ---
DBF_PATH = r'\\system-server\SYSTEM-NEW-OLD'


# --------------------


class ReportGeneratorApp(QMainWindow):
    def __init__(self):
        super().__init__()
        self.init_ui()

    def init_ui(self):
        self.setWindowTitle('Delivery Record Exporter (Final Version)')
        self.setGeometry(200, 200, 450, 220)

        self._create_menu_bar()

        central_widget = QWidget()
        self.setCentralWidget(central_widget)

        layout = QVBoxLayout(central_widget)

        date1_layout = QHBoxLayout()
        date1_layout.addWidget(QLabel("Date From:"))
        self.txt_date1 = QDateEdit(calendarPopup=True)
        self.txt_date1.setDate(QDate.currentDate().addMonths(-1))
        date1_layout.addWidget(self.txt_date1)
        layout.addLayout(date1_layout)

        date2_layout = QHBoxLayout()
        date2_layout.addWidget(QLabel("Date To:"))
        self.txt_date2 = QDateEdit(calendarPopup=True)
        self.txt_date2.setDate(QDate.currentDate())
        date2_layout.addWidget(self.txt_date2)
        layout.addLayout(date2_layout)

        layout.addStretch(1)

        self.btn_generate = QPushButton("Generate and Export to Excel")
        self.btn_generate.clicked.connect(self.run_report_logic)
        layout.addWidget(self.btn_generate)

    def _create_menu_bar(self):
        menu_bar = self.menuBar()
        file_menu = menu_bar.addMenu("&File")
        exit_action = QAction("Exit", self)
        exit_action.triggered.connect(self.close)
        file_menu.addAction(exit_action)
        tools_menu = menu_bar.addMenu("&Tools")
        diagnostic_action = QAction("Print Record Structure to Console", self)
        diagnostic_action.triggered.connect(self.run_diagnostic_check)
        tools_menu.addAction(diagnostic_action)

    def run_report_logic(self):
        date_from = self.txt_date1.date().toPyDate()
        date_to = self.txt_date2.date().toPyDate()

        if date_from > date_to:
            QMessageBox.warning(self, "Invalid Date Range",
                                "'Date From' cannot be after 'Date To'. Please correct the dates.")
            self.txt_date1.setFocus()
            return

        self.read_dbfs_and_export(date_from, date_to)

    def read_dbfs_and_export(self, start_date, end_date):
        formula01_path = os.path.join(DBF_PATH, 'TBL_FORMULA01.dbf')
        formula02_path = os.path.join(DBF_PATH, 'TBL_FORMULA02.dbf')

        def is_marked_deleted(record):
            val = record.get('t_deleted')
            if isinstance(val, bool): return val
            if isinstance(val, int): return val != 0
            if isinstance(val, str): return val.strip().upper() in ('T', 'Y')
            return False

        QMessageBox.information(self, "Processing...", "Reading DBF files... This may take a moment.")
        QApplication.processEvents()

        try:
            formula01_data = {}
            table1 = DBF(formula01_path, lowernames=True, char_decode_errors='ignore')

            for record in table1:
                if is_marked_deleted(record): continue
                record_date = record.get('t_cmdate')
                if isinstance(record_date, datetime.date) and start_date <= record_date <= end_date:
                    uid = record.get('t_uid')
                    if uid is not None:
                        formula01_data[uid] = record

            results = []
            table2 = DBF(formula02_path, lowernames=True, char_decode_errors='ignore')

            for record02 in table2:
                if is_marked_deleted(record02): continue
                uid = record02.get('t_uid')
                if uid in formula01_data:
                    record01 = formula01_data[uid]
                    final_row = (
                        record01.get('t_uid'),
                        record01.get('t_cmdate'),
                        record01.get('t_customer'),
                        record01.get('t_prodcode'),
                        record02.get('t_matcode'),
                        record02.get('t_con'),
                        record02.get('t_deleted')
                    )
                    results.append(final_row)

        except Exception as e:
            QMessageBox.critical(self, "Error", f"An error occurred:\n{e}")
            return

        # --- Check for skipped UIDs before exporting ---
        self.check_for_skipped_uids(results)

        if not results:
            QMessageBox.information(self, "No Data", "No matching records were found for the selected date range.")
            return

        self.export_to_excel(results)

    def check_for_skipped_uids(self, results):
        """
        Checks for non-consecutive UIDs and ALWAYS shows a dialog box with the result.
        """
        if not results:
            return  # No data to check, so no dialog is needed here.

        uids = sorted(list({row[0] for row in results}))

        if not uids:
            return

        min_uid = uids[0]
        max_uid = uids[-1]

        expected_uids = set(range(min_uid, max_uid + 1))
        actual_uids = set(uids)

        missing_uids = sorted(list(expected_uids - actual_uids))

        # --- MODIFIED: Show a dialog for both success and failure cases ---
        if missing_uids:
            # Show a WARNING dialog if there are skips
            message = (f"Warning: The following UIDs are missing in the sequence from "
                       f"{min_uid} to {max_uid} for the selected date range:\n\n")

            display_list = [str(uid) for uid in missing_uids[:20]]
            message += ", ".join(display_list)

            if len(missing_uids) > 20:
                message += f"\n...and {len(missing_uids) - 20} more."

            QMessageBox.warning(self, "UID Sequence Check: Gaps Found", message)
        else:
            # Show an INFORMATION dialog if everything is ok
            message = (f"UID sequence is complete.\n\nNo skips were found in the range from "
                       f"{min_uid} to {max_uid}.")
            QMessageBox.information(self, "UID Sequence Check: OK", message)

    def export_to_excel(self, data):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "prod_formula"

        headers = ['f1_t_uid', 't_date', 't_customer', 't_prodcode', 't_matcode', 't_con', 'f2_t_deleted']
        ws.append(headers)

        for row_data in data:
            processed_row = []
            for index, item in enumerate(row_data):
                if index == 1 and isinstance(item, datetime.date):
                    processed_row.append(item.strftime('%m/%d/%Y'))
                elif item is None:
                    processed_row.append(0)
                else:
                    processed_row.append(item)
            ws.append(processed_row)

        default_filename = "prod_formula.xlsx"

        filepath, _ = QFileDialog.getSaveFileName(self, "Save Excel File", default_filename, "Excel Files (*.xlsx)")
        if filepath:
            try:
                wb.save(filepath)
                QMessageBox.information(self, "Success", f"Report successfully generated and saved to:\n{filepath}")
            except Exception as e:
                QMessageBox.critical(self, "File Save Error", f"Could not save the Excel file.\nError: {e}")

    def run_diagnostic_check(self):
        QMessageBox.information(self, "Check Console", "Printing first record of each file to console...")
        print("\n" + "=" * 10 + " DBF DIAGNOSTIC (dbfread) " + "=" * 10)

        for fname in ['TBL_FORMULA01.dbf', 'TBL_FORMULA02.dbf']:
            fpath = os.path.join(DBF_PATH, fname)
            print(f"\n--- Reading: {fname} ---")
            if not os.path.exists(fpath):
                print("FILE NOT FOUND")
                continue

            try:
                table = DBF(fpath, lowernames=True, char_decode_errors='ignore')
                count = 0
                for record in table:
                    print("First Record Data:")
                    for key, value in record.items():
                        print(f"  {key}: {value} (Type: {type(value)})")
                    count += 1
                    break
                if count == 0:
                    print("Table is empty.")
            except Exception as e:
                print(f"Error reading file: {e}")


if __name__ == '__main__':
    app = QApplication(sys.argv)
    window = ReportGeneratorApp()
    window.show()
    sys.exit(app.exec())