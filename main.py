import sys
import os
import pandas as pd
import openpyxl
from PyQt5.QtWidgets import (QApplication, QWidget, QVBoxLayout, QHBoxLayout, 
                             QLabel, QPushButton, QLineEdit, QMessageBox, QFrame,
                             QListWidget, QListWidgetItem, QRadioButton, QGroupBox)
from PyQt5.QtCore import Qt, pyqtSignal
from PyQt5.QtGui import QIcon

def resource_path(relative_path):
    """ Get the absolute path to resources for PyInstaller bundling """
    try:
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.abspath(".")
    return os.path.join(base_path, relative_path)

class DragDropLabel(QFrame):
    fileDropped = pyqtSignal(str)

    def __init__(self, title):
        super().__init__()
        self.setAcceptDrops(True)
        self.file_path = ""
        self.title = title
        
        self.setFrameStyle(QFrame.StyledPanel | QFrame.Sunken)
        self.setStyleSheet("""
            QFrame {
                border: 2px dashed #a0a0a0;
                border-radius: 8px;
                background-color: #f9f9f9;
                padding: 12px;
            }
            QFrame:hover {
                border-color: #0078d7;
                background-color: #f0f7ff;
            }
        """)
        
        layout = QVBoxLayout()
        self.label = QLabel(f"Drag and drop source file here {title}\n")
        self.label.setAlignment(Qt.AlignCenter)
        self.label.setStyleSheet("color: #555; font-size: 13px; font-weight: bold;")
        layout.addWidget(self.label)
        self.setLayout(layout)

    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()

    def dropEvent(self, event):
        urls = event.mimeData().urls()
        if urls:
            path = urls[0].toLocalFile()
            if path.endswith(('.xlsx', '.xls')):
                self.file_path = path
                self.label.setText(f"Selected:\n{os.path.basename(path)}")
                self.setStyleSheet("QFrame { border: 2px solid #28a745; background-color: #eafaf1; }")
                self.fileDropped.emit(path)
            else:
                QMessageBox.warning(self, "Error", "Invalid file type. Please select Excel files only!")

class ExcelManagerApp(QWidget):
    def __init__(self):
        super().__init__()
        self.initUI()

    def initUI(self):
        self.setWindowTitle("Excel Filtering & Classification")
        self.setGeometry(200, 50, 580, 750)
        self.setLayoutDirection(Qt.LeftToRight)
        
        icon_path = resource_path("app_icon.ico")
        if os.path.exists(icon_path):
            self.setWindowIcon(QIcon(icon_path))

        main_layout = QVBoxLayout()
        main_layout.setSpacing(10)

        self.source_drop = DragDropLabel("(Required)")
        self.template_drop = DragDropLabel("(Optional)")
        self.source_drop.fileDropped.connect(self.load_source_columns)

        main_layout.addWidget(self.source_drop)
        main_layout.addWidget(self.template_drop)

        config_layout = QVBoxLayout()
        
        h1 = QHBoxLayout()
        lbl1 = QLabel("Column Headers Row Number:")
        lbl1.setAlignment(Qt.AlignLeft | Qt.AlignVCenter)
        h1.addWidget(lbl1)
        self.src_header_input = QLineEdit("1")
        self.src_header_input.editingFinished.connect(self.load_source_columns)
        h1.addWidget(self.src_header_input)
        config_layout.addLayout(h1)

        h2 = QHBoxLayout()
        lbl2 = QLabel("Data Starting Row Number:")
        lbl2.setAlignment(Qt.AlignLeft | Qt.AlignVCenter)
        h2.addWidget(lbl2)
        self.target_start_input = QLineEdit("2")
        h2.addWidget(self.target_start_input)
        config_layout.addLayout(h2)

        main_layout.addLayout(config_layout)

        col_group = QGroupBox("Select Column(s) to Group/Filter By 🎯")
        col_layout = QVBoxLayout()
        self.col_list_widget = QListWidget()
        self.col_list_widget.setStyleSheet("max-height: 120px;")
        col_layout.addWidget(self.col_list_widget)
        col_group.setLayout(col_layout)
        main_layout.addWidget(col_group)
        
        sheet_group = QGroupBox("Sheet Organization Mode ✨")
        sheet_layout = QVBoxLayout()
        self.radio_use_existing = QRadioButton("Use existing template sheets")
        self.radio_use_existing.setChecked(True)
        self.radio_create_new = QRadioButton("Create new sheets for each group")
        sheet_layout.addWidget(self.radio_use_existing)
        sheet_layout.addWidget(self.radio_create_new)
        sheet_group.setLayout(sheet_layout)
        main_layout.addWidget(sheet_group)

        dir_group = QGroupBox("Sheet Orientation")
        dir_layout = QHBoxLayout()
        self.radio_ltr = QRadioButton("Left-to-Right (LTR)")
        self.radio_ltr.setChecked(True)
        self.radio_rtl = QRadioButton("Right-to-Left (RTL)")
        dir_layout.addWidget(self.radio_ltr)
        dir_layout.addWidget(self.radio_rtl)
        dir_group.setLayout(dir_layout)
        main_layout.addWidget(dir_group)

        file_group = QGroupBox("Output File Settings 📝")
        file_layout = QHBoxLayout()
        lbl_out = QLabel("Output File Name:")
        lbl_out.setAlignment(Qt.AlignLeft | Qt.AlignVCenter)
        file_layout.addWidget(lbl_out)
        self.out_filename_input = QLineEdit("Filtered_Excel_File")
        self.out_filename_input.setStyleSheet("padding: 4px; font-size: 13px;")
        file_layout.addWidget(self.out_filename_input)
        file_group.setLayout(file_layout)
        main_layout.addWidget(file_group)

        self.run_btn = QPushButton("🚀 Start Processing")
        self.run_btn.setStyleSheet("""
            QPushButton {
                background-color: #0078d7;
                color: white;
                font-size: 15px;
                font-weight: bold;
                padding: 12px;
                border-radius: 6px;
            }
            QPushButton:hover {
                background-color: #005a9e;
            }
        """)
        self.run_btn.clicked.connect(self.process_files)
        main_layout.addWidget(self.run_btn)

        footer_label = QLabel("Made with ❤️ by AYOUB_LAG | V 1.0")
        footer_label.setAlignment(Qt.AlignCenter)  
        footer_label.setStyleSheet("""
            QLabel {
                color: #777777;
                font-size: 11px;
                padding-top: 6px;
            }
        """)
        main_layout.addWidget(footer_label)

        self.setLayout(main_layout)


    def load_source_columns(self):
        src_path = self.source_drop.file_path
        if not src_path or not os.path.exists(src_path):
            return

        try:
            header_row = int(self.src_header_input.text()) - 1
            df_preview = pd.read_excel(src_path, header=header_row, nrows=1)
            
            self.col_list_widget.clear()
            for col in df_preview.columns:
                col_name = str(col).replace('\xa0', ' ').strip()
                if col_name and not col_name.startswith("Unnamed:"):
                    item = QListWidgetItem(col_name)
                    item.setFlags(item.flags() | Qt.ItemIsUserCheckable)
                    item.setCheckState(Qt.Unchecked)
                    self.col_list_widget.addItem(item)

        except Exception:
            pass

    def process_files(self):
        src_path = self.source_drop.file_path
        tpl_path = self.template_drop.file_path

        if not src_path:
            QMessageBox.critical(self, "Error", "Please select the main source file!")
            return

        selected_cols = []
        for i in range(self.col_list_widget.count()):
            item = self.col_list_widget.item(i)
            if item.checkState() == Qt.Checked:
                selected_cols.append(item.text())

        if not selected_cols:
            QMessageBox.warning(self, "Warning", "Please select at least one column to classify/filter by!")
            return

        try:
            src_header_row = int(self.src_header_input.text()) - 1
            target_start_row = int(self.target_start_input.text())
            template_header_row = max(1, target_start_row - 1)
            is_rtl = self.radio_rtl.isChecked()

            df = pd.read_excel(src_path, header=src_header_row)
            df.columns = df.columns.astype(str).str.replace('\xa0', ' ').str.strip()

            has_template = bool(tpl_path and os.path.exists(tpl_path))
            if has_template:
                wb = openpyxl.load_workbook(tpl_path)
            else:
                wb = openpyxl.Workbook()
                wb.remove(wb.active)

            report = []
            total_rows = 0
            create_brand_new = self.radio_create_new.isChecked() or not has_template

            grouped = df.groupby(selected_cols)

            for group_key, group in grouped:
                if isinstance(group_key, tuple):
                    sheet_name = " - ".join([str(k).strip() for k in group_key])
                else:
                    sheet_name = str(group_key).strip()

                clean_sheet_title = sheet_name[:31]
                ws = None

                if not create_brand_new and clean_sheet_title in wb.sheetnames:
                    ws = wb[clean_sheet_title]
                elif not create_brand_new:
                    for s in wb.sheetnames:
                        if s.strip().lower() in clean_sheet_title.lower() or clean_sheet_title.lower() in s.strip().lower():
                            ws = wb[s]
                            break

                if not ws:
                    ws = wb.create_sheet(title=clean_sheet_title)
                    for c_idx, col_name in enumerate(df.columns, start=1):
                        ws.cell(row=template_header_row, column=c_idx, value=col_name)

                col_mapping = {}
                for c_idx in range(1, ws.max_column + 1):
                    cell_val = str(ws.cell(row=template_header_row, column=c_idx).value or '').strip()
                    if cell_val:
                        for df_col in df.columns:
                            if df_col.strip().lower() == cell_val.lower():
                                col_mapping[df_col] = c_idx
                                break

                if not col_mapping:
                    for c_idx, col_name in enumerate(df.columns, start=1):
                        col_mapping[col_name] = c_idx

                current_row = target_start_row
                for _, row in group.iterrows():
                    for df_col, col_idx in col_mapping.items():
                        val = row[df_col]
                        ws.cell(row=current_row, column=col_idx, value="" if pd.isna(val) else val)
                    current_row += 1

                count = len(group)
                total_rows += count
                report.append(f"✓ Added {count} rows to sheet: [{ws.title}]")

            for sheet in wb.sheetnames:
                wb[sheet].sheet_view.rightToLeft = is_rtl

            out_filename = self.out_filename_input.text().strip() or "Filtered_Excel_File"
            if not out_filename.endswith('.xlsx'):
                out_filename += '.xlsx'
            
            output_dir = os.path.dirname(tpl_path) if has_template else os.path.dirname(src_path)
            save_path = os.path.join(output_dir, out_filename)
            wb.save(save_path)

            QMessageBox.information(
                self, 
                "Operation Completed Successfully ✨", 
                f"Total Processed Rows: {total_rows}\n\n"
                f"Details:\n" + "\n".join(report) + f"\n\n📁 Saved Path:\n{save_path}"
            )

        except Exception as e:
            QMessageBox.critical(self, "Processing Error", f"An error occurred:\n{str(e)}")

if __name__ == '__main__':
    app = QApplication(sys.argv)
    ex = ExcelManagerApp()
    ex.show()
    sys.exit(app.exec_())