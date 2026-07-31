import sys
import os
from pathlib import Path
import pandas as pd
from PyQt6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QLabel, QComboBox, QLineEdit, QPushButton, QListWidget, QListWidgetItem, QMessageBox
)
from PyQt6.QtCore import Qt

class MappingTableEditor(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle('Mapping Table Editor')
        self.setGeometry(100, 100, 600, 500)

        # Initialize data
        self.file_path = Path('./account_replacement.xlsx')
        self.remote_path = Path('w:/mm_import/account_replacement.xlsx')
        self.df = None
        self.current_sheet = '科目'  # Default to categories sheet
        self.load_data()

        # Setup UI
        self.init_ui()

    def load_data(self):
        """Load data from account_replacement.xlsx"""
        try:
            self.df = pd.read_excel(str(self.file_path), sheet_name=self.current_sheet)
        except FileNotFoundError:
            QMessageBox.critical(self, 'Error', f'File not found: {self.file_path}')
            sys.exit(1)
        except Exception as e:
            QMessageBox.critical(self, 'Error', f'Error loading file: {str(e)}')
            sys.exit(1)

    def init_ui(self):
        """Initialize UI components"""
        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        main_layout = QVBoxLayout()

        # Row 1: Category selection
        category_layout = QHBoxLayout()
        category_label = QLabel('Select Field:')
        self.category_combo = QComboBox()

        # Add field names to combobox
        field_names = ['其他', '紅利', '食物', '稅賦', '交通通訊', '文化娛樂',
                       '家居', '服飾', '美容', '健康保險', '教育', '禮物', '薪金', '津貼']
        self.category_combo.addItems(field_names)
        self.category_combo.currentTextChanged.connect(self.on_category_changed)

        category_layout.addWidget(category_label)
        category_layout.addWidget(self.category_combo)
        main_layout.addLayout(category_layout)

        # Row 2: Display current values for selected field
        values_label = QLabel('Current Values:')
        main_layout.addWidget(values_label)

        self.values_list = QListWidget()
        self.update_values_list()
        main_layout.addWidget(self.values_list)

        # Row 3: Input new value
        input_layout = QHBoxLayout()
        input_label = QLabel('Add New Value:')
        self.input_field = QLineEdit()
        self.input_field.setPlaceholderText('Enter new value')
        self.add_button = QPushButton('Add')
        self.add_button.clicked.connect(self.add_value)

        input_layout.addWidget(input_label)
        input_layout.addWidget(self.input_field)
        input_layout.addWidget(self.add_button)
        main_layout.addLayout(input_layout)

        # Row 4: Export button
        export_layout = QHBoxLayout()
        export_layout.addStretch()
        self.export_button = QPushButton('Export Mapping Table')
        self.export_button.clicked.connect(self.export_data)
        export_layout.addWidget(self.export_button)
        main_layout.addLayout(export_layout)

        central_widget.setLayout(main_layout)

    def on_category_changed(self):
        """Update values list when category changes"""
        self.update_values_list()

    def update_values_list(self):
        """Update the list of values for selected category"""
        self.values_list.clear()
        selected_field = self.category_combo.currentText()

        if selected_field in self.df.columns:
            values = self.df[selected_field].dropna().tolist()
            for value in values:
                item = QListWidgetItem(str(value))
                self.values_list.addItem(item)

    def add_value(self):
        """Add new value to selected field"""
        new_value = self.input_field.text().strip()

        if not new_value:
            QMessageBox.warning(self, 'Warning', 'Please enter a value')
            return

        selected_field = self.category_combo.currentText()

        # Find the next empty row or add to the end
        if selected_field in self.df.columns:
            # Add new row at the end with the new value in selected field
            new_row = pd.Series([None] * len(self.df.columns), index=self.df.columns)
            new_row[selected_field] = new_value
            self.df = pd.concat([self.df, pd.DataFrame([new_row])], ignore_index=True)

            # Update UI
            self.input_field.clear()
            self.update_values_list()
            QMessageBox.information(self, 'Success', f'Value "{new_value}" added successfully')
        else:
            QMessageBox.warning(self, 'Error', f'Field "{selected_field}" not found in table')

    def export_data(self):
        """Export mapping table back to account_replacement.xlsx (local and remote)"""
        try:
            # Write to local path
            with pd.ExcelWriter(str(self.file_path), engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
                self.df.to_excel(writer, sheet_name=self.current_sheet, index=False)

            exported_paths = [str(self.file_path)]

            # Write to remote path if accessible
            if self.remote_path.parent.exists():
                self.remote_path.parent.mkdir(parents=True, exist_ok=True)
                with pd.ExcelWriter(str(self.remote_path), engine='openpyxl', mode='a', if_sheet_exists='replace') as writer:
                    self.df.to_excel(writer, sheet_name=self.current_sheet, index=False)
                exported_paths.append(str(self.remote_path))

            success_msg = 'Mapping table exported successfully to:\n' + '\n'.join(exported_paths)
            QMessageBox.information(self, 'Success', success_msg)
        except Exception as e:
            QMessageBox.critical(self, 'Error', f'Error exporting file: {str(e)}')

def main():
    app = QApplication(sys.argv)
    window = MappingTableEditor()
    window.show()
    sys.exit(app.exec())

if __name__ == '__main__':
    main()
