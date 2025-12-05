import sys
import os
import datetime
import getpass
import openpyxl
from openpyxl.styles import Font, Alignment
from dbfread import DBF

from PyQt6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout, QLabel,
    QPushButton, QDateEdit, QLineEdit, QMessageBox, QFileDialog
)
from PyQt6.QtCore import QDate

# --- Configuration ---
DBF_PATH = r'F:\SIMS 2015\Update SIMS2016\database'

EXTERNAL_EXCEL_PATH = r'C:\Users\Administrator\Desktop\CONTAINER.xlsx'
EXTERNAL_SHEET_NAME = 'SALES'

ADMIN_USERS = {'PROD', 'MIS', 'MBPI'}
ADMIN_PASSWORD = '**ITADMIN**'


class SalesReportApp(QMainWindow):
    def __init__(self):
        super().__init__()
        self.current_user = getpass.getuser().strip().upper()
        self.is_admin_user = any(admin_name in self.current_user for admin_name in ADMIN_USERS)
        self.init_ui()

    def init_ui(self):
        self.setWindowTitle('Sales/Delivery Report Exporter')
        self.setGeometry(200, 200, 450, 250)

        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        layout = QVBoxLayout(central_widget)

        # -- Admin Password --
        self.pass_layout = QHBoxLayout()
        self.pass_layout.addWidget(QLabel("Admin Password:"))
        self.txt_pass = QLineEdit()
        self.txt_pass.setEchoMode(QLineEdit.EchoMode.Password)
        self.pass_layout.addWidget(self.txt_pass)
        layout.addLayout(self.pass_layout)

        for i in range(self.pass_layout.count()):
            self.pass_layout.itemAt(i).widget().setVisible(self.is_admin_user)

        # -- Date Selection --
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

        # -- Generate Button --
        self.btn_generate = QPushButton("Generate Sales Report")
        self.btn_generate.setStyleSheet("font-weight: bold; padding: 10px;")
        self.btn_generate.clicked.connect(self.run_report_logic)
        layout.addWidget(self.btn_generate)

    def run_report_logic(self):
        if self.is_admin_user:
            if self.txt_pass.text() != ADMIN_PASSWORD:
                QMessageBox.warning(self, "Access Denied", "Invalid Password.")
                return

        date_from = self.txt_date1.date().toPyDate()
        date_to = self.txt_date2.date().toPyDate()

        if date_from > date_to:
            QMessageBox.warning(self, "Date Error", "Date From cannot be after Date To.")
            return

        self.process_data(date_from, date_to)

    def get_value_smart(self, record, possible_names):
        """Helper to find a value by checking multiple possible field names (handles truncation)"""
        for name in possible_names:
            if name in record:
                return record[name]
        return None

    def load_customer_process_map(self):
        mapping = {}

        if not os.path.exists(EXTERNAL_EXCEL_PATH):
            print(f"External Excel not found at: {EXTERNAL_EXCEL_PATH}")
            return mapping  # Return empty, don't crash

        try:
            wb = openpyxl.load_workbook(EXTERNAL_EXCEL_PATH, data_only=True)
            if EXTERNAL_SHEET_NAME not in wb.sheetnames:
                print(f"Sheet '{EXTERNAL_SHEET_NAME}' not found in external Excel.")
                return mapping

            ws = wb[EXTERNAL_SHEET_NAME]

            # 1. Identify Column Indices from Row 1 (Headers)
            customer_col_idx = None
            process_col_idx = None

            # Iterate through the first row to find headers
            for cell in ws[1]:
                if not cell.value:
                    continue
                header_text = str(cell.value).strip().upper()

                # Logic to find the columns
                if header_text == "CUSTOMER":
                    customer_col_idx = cell.column - 1  # openpyxl is 1-based, we want 0-based for list access
                elif "CUSTOMER PROCESS" in header_text:
                    process_col_idx = cell.column - 1

            # If headers are missing, we can't map
            if customer_col_idx is None or process_col_idx is None:
                print("Could not find 'CUSTOMER' or 'CUSTOMER PROCESS' headers in CONTAINER.xlsx")
                return mapping

            # 2. Read Data
            for row in ws.iter_rows(min_row=2, values_only=True):
                # Ensure row has enough columns
                if len(row) > max(customer_col_idx, process_col_idx):
                    cust_name = row[customer_col_idx]
                    proc_val = row[process_col_idx]

                    if cust_name:
                        # Normalize name (Upper case + Strip spaces) for better matching
                        clean_name = str(cust_name).strip().upper()
                        mapping[clean_name] = proc_val

        except Exception as e:
            print(f"Error reading external Excel: {e}")
            # We return whatever we managed to load

        return mapping

    def process_data(self, start_date, end_date):
        file_header = os.path.join(DBF_PATH, 'tbl_delivery01.dbf')
        file_detail = os.path.join(DBF_PATH, 'tbl_delivery02.dbf')

        if not os.path.exists(file_header) or not os.path.exists(file_detail):
            QMessageBox.critical(self, "File Error", f"DBF files not found in:\n{DBF_PATH}")
            return

        QMessageBox.information(self, "Processing", "Reading database and external Excel...\nPlease wait.")
        QApplication.processEvents()

        # --- STEP 0: Load External Customer Process Map ---
        customer_process_map = self.load_customer_process_map()
        # --------------------------------------------------

        try:
            # --- DEBUG: CHECK COLUMNS (Popup) ---
            t1_debug = DBF(file_header, lowernames=True, char_decode_errors='ignore')
            t2_debug = DBF(file_detail, lowernames=True, char_decode_errors='ignore')
            debug_msg = "--- COLUMN INSPECTOR ---\n\n"
            debug_msg += f"HEADER (tbl_delivery01): {t1_debug.field_names}\n\n"
            debug_msg += f"DETAIL (tbl_delivery02): {t2_debug.field_names}"
            # Uncomment the next line if you still need to see the column names
            # QMessageBox.information(self, "VERIFY THESE COLUMNS", debug_msg)
            # ------------------------------------

            # --- Step 1: Read Header (tbl_delivery01) ---
            header_map = {}
            table1 = DBF(file_header, lowernames=True, char_decode_errors='ignore')

            for record in table1:
                # 1. Date Fix: DBF truncates names to 10 chars usually
                r_date = self.get_value_smart(record, ['t_billingdate', 't_billingd', 't_date'])

                # Date Type Conversion
                if isinstance(r_date, datetime.datetime):
                    r_date = r_date.date()

                if isinstance(r_date, datetime.date) and start_date <= r_date <= end_date:
                    dr_raw = record.get('t_drnum')
                    if dr_raw:
                        dr_key = str(dr_raw).strip()
                        header_map[dr_key] = record

            if not header_map:
                QMessageBox.information(self, "No Data", "No header records found in this date range.")
                return

            # --- Step 2: Read Details (tbl_delivery02) ---
            results = []
            table2 = DBF(file_detail, lowernames=True, char_decode_errors='ignore')

            for detail_rec in table2:
                # 2. Deleted Fix
                is_deleted = detail_rec.get('t_deleted')
                if is_deleted is True or str(is_deleted).strip().upper() in ['T', 'TRUE', 'Y', 'YES']:
                    continue

                dr_raw = detail_rec.get('t_drnum')
                if dr_raw:
                    dr_key = str(dr_raw).strip()

                    if dr_key in header_map:
                        header_rec = header_map[dr_key]

                        # --- RETRIEVE VALUES USING SMART HELPERS ---

                        # Date
                        val_date = self.get_value_smart(header_rec, ['t_billingdate', 't_billingd', 't_date'])
                        if isinstance(val_date, datetime.datetime): val_date = val_date.date()

                        # Total / Extension (Try 10 char limit version)
                        val_total = self.get_value_smart(detail_rec, ['t_extension', 't_extensio', 't_total'])

                        # Cancelled (Try 10 char limit version)
                        val_cancel = self.get_value_smart(header_rec, ['t_cancelled', 't_cancelle', 'cancelled'])

                        # --- CUSTOMER PROCESS LOOKUP ---
                        db_cust_name = header_rec.get('t_customer', '')
                        cust_process_value = ""

                        if db_cust_name:
                            # Normalize key for lookup
                            lookup_key = str(db_cust_name).strip().upper()
                            # Get value from map, default to empty string if not found
                            cust_process_value = customer_process_map.get(lookup_key, "")
                        # -------------------------------

                        row_data = (
                            header_rec.get('t_drnum'),  # 0. DR NUMBER
                            val_date,  # 1. DR DATE
                            header_rec.get('t_customer'),  # 2. CUSTOMER
                            detail_rec.get('t_qty'),  # 3. QTY
                            detail_rec.get('t_prodcode'),  # 4. PRODCODE
                            detail_rec.get('t_price'),  # 5. PRICE
                            val_total,  # 6. TOTAL
                            val_cancel,  # 7. CANCELLED
                            detail_rec.get('t_seq'),  # 8. T_SEQ
                            header_rec.get('t_salesp'),  # 9. SALESMAN
                            cust_process_value  # 10. CUSTOMER PROCESS
                        )
                        results.append(row_data)

        except Exception as e:
            QMessageBox.critical(self, "Error", f"Error during processing: {e}")
            return

        if not results:
            QMessageBox.information(self, "No Data", "Headers found, but no undeleted details matched.")
            return

        self.export_to_excel(results)

    def export_to_excel(self, data):
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "DeliveryData"
        bold_font = Font(bold=True)
        center_align = Alignment(horizontal='center')

        headers = [
            'DR NUMBER', 'DR DATE', 'CUSTOMER', 'QTY', 'PRODCODE',
            'PRICE PER KG', 'TOTAL', 'CANCELLED', 'T_SEQ', 'SALESMAN', 'CUSTOMER PROCESS'
        ]

        for col_num, header_title in enumerate(headers, 1):
            cell = ws.cell(row=1, column=col_num, value=header_title)
            cell.font = bold_font
            cell.alignment = center_align

        for row_idx, row_data in enumerate(data, start=2):
            for col_idx, value in enumerate(row_data, start=1):
                cell = ws.cell(row=row_idx, column=col_idx)

                if value is None:
                    # Numeric Columns (Qty=4, Price=6, Total=7, Seq=9)
                    if col_idx in [4, 6, 7, 9]:
                        cell.value = 0
                    else:
                        cell.value = ""
                elif isinstance(value, datetime.date):
                    cell.value = value.strftime('%m/%d/%Y')
                elif isinstance(value, bool):
                    # Export True/False directly (Excel handles formatting)
                    cell.value = value
                else:
                    cell.value = value

        for column_cells in ws.columns:
            length = max(len(str(cell.value) if cell.value else "") for cell in column_cells)
            ws.column_dimensions[column_cells[0].column_letter].width = length + 2

        default_filename = f"Sales_Report_{datetime.date.today().strftime('%Y%m%d')}.xlsx"
        filepath, _ = QFileDialog.getSaveFileName(self, "Save Excel File", default_filename, "Excel Files (*.xlsx)")

        if filepath:
            try:
                wb.save(filepath)
                QMessageBox.information(self, "Success", f"Report saved:\n{filepath}")
            except Exception as e:
                QMessageBox.critical(self, "Error", f"Could not save file.\nError: {e}")


if __name__ == '__main__':
    app = QApplication(sys.argv)
    window = SalesReportApp()
    window.show()
    sys.exit(app.exec())