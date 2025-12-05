import sys
import os
import datetime
import getpass
import openpyxl
from dbfread import DBF

from PyQt6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout, QLabel,
    QPushButton, QDateEdit, QLineEdit, QMessageBox, QFileDialog
)
from PyQt6.QtGui import QAction
from PyQt6.QtCore import QDate

# --- Configuration ---
DBF_PATH = r'\\system-server\SYSTEM-NEW-OLD'
ADMIN_USERS = {'PROD', 'MIS', 'MBPI'}
ADMIN_PASSWORD = '**ITADMIN**'


# --------------------


class ProductionReportApp(QMainWindow):
    def __init__(self):
        super().__init__()
        self.current_user = getpass.getuser().strip().upper()
        self.is_admin_user = any(admin_name in self.current_user for admin_name in ADMIN_USERS)
        self.init_ui()

    def init_ui(self):
        self.setWindowTitle('Production Report Exporter')
        self.setGeometry(200, 200, 450, 220)

        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        layout = QVBoxLayout(central_widget)

        self.pass_layout = QHBoxLayout()
        self.pass_layout.addWidget(QLabel("Admin Password:"))
        self.txt_pass = QLineEdit()
        self.txt_pass.setEchoMode(QLineEdit.EchoMode.Password)
        self.pass_layout.addWidget(self.txt_pass)
        layout.addLayout(self.pass_layout)
        for i in range(self.pass_layout.count()):
            self.pass_layout.itemAt(i).widget().setVisible(self.is_admin_user)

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

    def run_report_logic(self):
        if self.is_admin_user:
            if self.txt_pass.text() != ADMIN_PASSWORD:
                QMessageBox.warning(self, "Administrator Password Required",
                                    "The administrator password was empty or invalid. Please try again.")
                self.txt_pass.setFocus()
                return

        date_from = self.txt_date1.date().toPyDate()
        date_to = self.txt_date2.date().toPyDate()

        if date_from > date_to:
            QMessageBox.warning(self, "Invalid Date Range",
                                "'Date From' cannot be after 'Date To'. Please correct the dates.")
            self.txt_date1.setFocus()
            return

        self.read_dbfs_and_export(date_from, date_to)

    def read_dbfs_and_export(self, start_date, end_date):
        prod01_path = os.path.join(DBF_PATH, 'TBL_PROD01.dbf')
        prod02_path = os.path.join(DBF_PATH, 'TBL_PROD02.dbf')

        QMessageBox.information(self, "Processing...", "Reading DBF files... This may take a moment.")
        QApplication.processEvents()

        try:
            prod01_filtered_by_date = {}
            table1 = DBF(prod01_path, lowernames=True, char_decode_errors='ignore')
            for record in table1:
                record_date = record.get('t_cdate')
                if isinstance(record_date, datetime.date) and start_date <= record_date <= end_date:
                    prod_id = record.get('t_prodid')
                    if prod_id is not None:
                        prod01_filtered_by_date[prod_id] = record

            results = []
            mismatched_ids = []
            table2 = DBF(prod02_path, lowernames=True, char_decode_errors='ignore')
            for record02 in table2:
                prod_id = record02.get('t_prodid')
                if prod_id in prod01_filtered_by_date:
                    record01 = prod01_filtered_by_date[prod_id]

                    deleted01 = record01.get('t_deleted', False)
                    deleted02 = record02.get('t_deleted', False)

                    if not deleted01 and not deleted02:
                        final_row = (
                            record01.get('t_prodid'), record02.get('t_prodid'), record01.get('t_customer'),
                            record01.get('t_prodcode'), record01.get('t_ld'), record02.get('t_seq'),
                            record02.get('t_matcode'), record02.get('t_wt'), record02.get('t_deleted'),
                            record01.get('t_cdate'), record01.get('t_note'), record01.get('t_qtybatch'),
                        )
                        results.append(final_row)
                    else:
                        mismatched_ids.append(prod_id)

        except Exception as e:
            QMessageBox.critical(self, "Error", f"An error occurred during data processing:\n{e}")
            return

        if mismatched_ids:
            message = "The following PROD IDs were found but excluded because one or both records were marked as deleted:\n\n"
            display_list = [str(pid) for pid in sorted(list(set(mismatched_ids)))[:20]]
            message += ", ".join(display_list)
            if len(mismatched_ids) > 20:
                message += f"\n...and {len(mismatched_ids) - 20} more."
            QMessageBox.warning(self, "Data Integrity Warning", message)
        else:
            QMessageBox.information(self, "Data Integrity Check OK",
                                    "No mismatched 'deleted' flags found for the selected records.")

        if not results:
            QMessageBox.information(self, "No Data",
                                    "No valid records (where both tables are not deleted) were found for the selected date range.")
            return

        self.export_to_excel(results)

    def export_to_excel(self, data):
        wb = openpyxl.Workbook()
        ws = wb.active
        # --- MODIFIED: Changed the sheet name ---
        ws.title = "prod_data"

        headers = [
            'prod-1_t_prodid', 'prod-02_t_prodid', 't_customer', 't_prodcode', 't_dosage', 't_seq', 't_matcode',
            't_wt', 't_deleted', 't_cdate', '# per batch', '# batch get number', 't_qtybatch'
        ]
        ws.append(headers)

        for row_index, row_data in enumerate(data, start=2):
            processed_row = []
            for item in row_data:
                if item is None:
                    processed_row.append(0)
                elif isinstance(item, datetime.date):
                    processed_row.append(item.strftime('%m/%d/%Y'))
                else:
                    processed_row.append(item)

            formula = f'=IFERROR(LEFT(K{row_index},FIND(" ",K{row_index})-1), 0)'
            processed_row.insert(11, formula)

            ws.append(processed_row)

        # --- MODIFIED: Changed the default filename ---
        default_filename = "prod_data.xlsx"

        filepath, _ = QFileDialog.getSaveFileName(self, "Save Excel File", default_filename, "Excel Files (*.xlsx)")
        if filepath:
            try:
                wb.save(filepath)
                QMessageBox.information(self, "Success", f"Report successfully generated and saved to:\n{filepath}")
            except Exception as e:
                QMessageBox.critical(self, "File Save Error", f"Could not save the Excel file.\nError: {e}")


if __name__ == '__main__':
    app = QApplication(sys.argv)
    window = ProductionReportApp()
    window.show()
    sys.exit(app.exec())