#!/usr/bin/env python3

import sys
import os
import re
from pathlib import Path
from datetime import datetime as dt

import pandas as pd
import numpy as np
from PyQt6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QLabel, QLineEdit, QTextEdit, QPushButton, QComboBox, QMessageBox,
    QGroupBox, QSpinBox, QDoubleSpinBox
)
from PyQt6.QtCore import Qt

# Path handling for local development vs. network mount
if os.name == 'nt':
    rpath = Path('w:/')
else:
    rpath = Path('/volume1/aria2')

# Fallback to current directory if network path doesn't exist
if not rpath.exists():
    rpath = Path.cwd()


def ret_key(dft, string):
    """Look up a string in the account/category dictionary, return standardized key or original string."""
    for f in dft:
        mylist = set(list(dft[f].values()))
        if np.nan in mylist:
            mylist.remove(np.nan)
        if string in mylist:
            return f
    return string


def ret_keyinnote(dft, string):
    """Search for partial matches in note data, return field name if found."""
    for f in dft:
        mylist = set(list(dft[f].values()))
        if np.nan in mylist:
            mylist.remove(np.nan)
        for k in mylist:
            if string.find(str(k)) != -1:
                return f
    return string


class TransactionImportApp(QMainWindow):
    def __init__(self):
        super().__init__()
        self.rpath = rpath
        self.load_mapping_tables()
        self.init_ui()
        self.load_import_data()

    def init_ui(self):
        """Initialize the user interface."""
        self.setWindowTitle('Transaction Import Tool')
        self.setGeometry(100, 100, 900, 800)

        central_widget = QWidget()
        self.setCentralWidget(central_widget)
        main_layout = QVBoxLayout(central_widget)

        # ========== Transaction Import Section ==========
        import_group = QGroupBox('Transaction Import')
        import_layout = QVBoxLayout()

        # Account dropdown (from credit_card.list)
        account_layout = QHBoxLayout()
        account_layout.addWidget(QLabel('Account:'))
        self.account_combo = QComboBox()
        self.load_accounts()
        account_layout.addWidget(self.account_combo)
        account_layout.addStretch()
        import_layout.addLayout(account_layout)

        # Date input
        date_label = QLabel('Date (one per line):')
        import_layout.addWidget(date_label)
        self.date_input = QTextEdit()
        self.date_input.setPlaceholderText('e.g.\n2026/6/12\n2026/6/13')
        self.date_input.setMinimumHeight(60)
        import_layout.addWidget(self.date_input)

        # Note input
        note_label = QLabel('Note (one per line):')
        import_layout.addWidget(note_label)
        self.note_input = QTextEdit()
        self.note_input.setPlaceholderText('e.g.\nGrocery\nGas station')
        self.note_input.setMinimumHeight(60)
        import_layout.addWidget(self.note_input)

        # Amount input
        amount_label = QLabel('Amount (one per line):')
        import_layout.addWidget(amount_label)
        self.amount_input = QTextEdit()
        self.amount_input.setPlaceholderText('e.g.\n100.50\n-500\n(negative for income)')
        self.amount_input.setMinimumHeight(60)
        import_layout.addWidget(self.amount_input)

        # Export button
        button_layout = QHBoxLayout()
        button_layout.addStretch()
        self.export_xlsx_button = QPushButton('Export import.xlsx')
        self.export_xlsx_button.setMinimumWidth(150)
        self.export_xlsx_button.clicked.connect(self.export_xlsx)
        button_layout.addWidget(self.export_xlsx_button)

        self.export_tsv_button = QPushButton('Export import.tsv')
        self.export_tsv_button.setMinimumWidth(150)
        self.export_tsv_button.clicked.connect(self.export_tsv)
        button_layout.addWidget(self.export_tsv_button)

        clear_button = QPushButton('Clear')
        clear_button.setMinimumWidth(100)
        clear_button.clicked.connect(self.clear_inputs)
        button_layout.addWidget(clear_button)

        import_layout.addLayout(button_layout)
        import_group.setLayout(import_layout)
        main_layout.addWidget(import_group)

        main_layout.addStretch()

    def load_mapping_tables(self):
        """Load mapping tables from account_replacement.xlsx."""
        try:
            xlsx_path = Path('account_replacement.xlsx')
            if not xlsx_path.exists():
                xlsx_path = self.rpath / 'account_replacement.xlsx'

            if xlsx_path.exists():
                df = pd.read_excel(xlsx_path, sheet_name='帳戶')
                self.dft_account = df.to_dict()
                df = pd.read_excel(xlsx_path, sheet_name='科目')
                self.dft_category = df.to_dict()
                df = pd.read_excel(xlsx_path, sheet_name='Note')
                self.dft_note = df.to_dict()
            else:
                QMessageBox.warning(self, 'Warning', 'account_replacement.xlsx not found.')
                self.dft_account = {}
                self.dft_category = {}
                self.dft_note = {}
        except Exception as e:
            QMessageBox.warning(self, 'Warning', f'Failed to load mapping tables: {e}')
            self.dft_account = {}
            self.dft_category = {}
            self.dft_note = {}

    def load_accounts(self):
        """Load account options from credit_card.list file."""
        try:
            list_path = Path('credit_card.list')
            if not list_path.exists():
                list_path = self.rpath / 'credit_card.list'

            if list_path.exists():
                with open(list_path, 'r', encoding='utf-8') as f:
                    accounts = [line.strip() for line in f if line.strip()]
                self.account_combo.addItems(accounts)
            else:
                QMessageBox.warning(self, 'Warning', 'credit_card.list not found.')
                self.account_combo.addItem('')
        except Exception as e:
            QMessageBox.warning(self, 'Warning', f'Failed to load accounts: {e}')
            self.account_combo.addItem('')

    def _clean_account_name(self, account):
        """Remove numbers in parentheses from account name for export."""
        return re.sub(r'\(\d+\)', '', account).strip()

    def load_import_data(self):
        """Determine the path for import.xlsx (don't load existing data)."""
        xlsx_path = Path('import.xlsx')
        if not xlsx_path.exists():
            xlsx_path = self.rpath / 'mm_import' / 'import.xlsx'
        self.xlsx_path = xlsx_path


    def clear_inputs(self):
        """Clear all input fields."""
        self.date_input.clear()
        self.note_input.clear()
        self.amount_input.clear()

    def _parse_input(self):
        """Parse and validate input fields. Returns (dates, notes, amounts, account) or None on error."""
        dates = [d.strip() for d in self.date_input.toPlainText().strip().split('\n') if d.strip()]
        notes = [n.strip() for n in self.note_input.toPlainText().strip().split('\n') if n.strip()]
        amounts = [a.strip() for a in self.amount_input.toPlainText().strip().split('\n') if a.strip()]
        account = self._clean_account_name(self.account_combo.currentText())

        # Validation
        if not dates or not notes or not amounts:
            QMessageBox.warning(self, 'Error', 'Please fill in Date, Note, and Amount fields.')
            return None

        if not account:
            QMessageBox.warning(self, 'Error', 'Please select an Account.')
            return None

        if len(dates) != len(notes) or len(notes) != len(amounts):
            QMessageBox.warning(
                self, 'Error',
                f'Mismatch: Date ({len(dates)}), Note ({len(notes)}), Amount ({len(amounts)}) lines.\n'
                'All three fields must have the same number of lines.'
            )
            return None

        return dates, notes, amounts, account

    def _create_records(self, dates, notes, amounts, account):
        """Create transaction records. Returns list of records or None on error."""
        new_records = []
        for i, (date, note, amount) in enumerate(zip(dates, notes, amounts)):
            try:
                amount_clean = amount.replace(',', '')
                amt_float = float(amount_clean)
                if amt_float < 0:
                    ie = 'Income'
                    amt_float = abs(amt_float)
                else:
                    ie = 'Expense'

                new_records.append({
                    'Date': date,
                    'Account': account,
                    'Category': '',
                    'Subcategory': '',
                    'Note': note,
                    'Amount': amt_float,
                    'Income/Expense': ie,
                    'Description': ''
                })
            except ValueError:
                QMessageBox.warning(self, 'Error', f'Invalid amount at line {i+1}: "{amount}"')
                return None

        return new_records

    def export_xlsx(self):
        """Export transaction records to import.xlsx."""
        self.load_mapping_tables()
        try:
            parsed = self._parse_input()
            if parsed is None:
                return

            dates, notes, amounts, account = parsed
            new_records = self._create_records(dates, notes, amounts, account)
            if new_records is None:
                return

            # Create DataFrame and replace entire file
            df_export = pd.DataFrame(new_records)

            # Ensure directory exists
            self.xlsx_path.parent.mkdir(parents=True, exist_ok=True)
            df_export.to_excel(self.xlsx_path, index=False)

            QMessageBox.information(
                self, 'Success',
                f'Successfully exported {len(new_records)} record(s) to:\n{self.xlsx_path}'
            )

        except Exception as e:
            QMessageBox.critical(self, 'Error', f'Export failed: {str(e)}')

    def export_tsv(self):
        """Export transaction records to import.tsv with full data processing."""
        self.load_mapping_tables()
        try:
            parsed = self._parse_input()
            if parsed is None:
                return

            dates, notes, amounts, account = parsed
            new_records = self._create_records(dates, notes, amounts, account)
            if new_records is None:
                return

            # Create DataFrame
            df = pd.DataFrame(new_records)

            # Apply mm_import.py rules
            df['Account'] = df['Account'].apply(lambda acc: ret_key(self.dft_account, acc))

            # Process each record
            for i in range(len(df)):
                df.at[i, 'Note'] = df.at[i, 'Note'].strip()
                df.at[i, 'Category'] = ret_keyinnote(self.dft_category, df.at[i, 'Note'])

                # Zero amount defaults to '其他'
                if df.at[i, 'Amount'] == 0:
                    df.at[i, 'Category'] = '其他'

                # Negative amounts become Income with '其他' category
                if df.at[i, 'Amount'] < 0:
                    df.at[i, 'Amount'] = -df.at[i, 'Amount']
                    df.at[i, 'Income/Expense'] = 'Income'
                    df.at[i, 'Category'] = '其他'
                else:
                    if df.at[i, 'Income/Expense'] != 'Income':
                        df.at[i, 'Income/Expense'] = 'Expense'
                    else:
                        df.at[i, 'Category'] = '其他'

            # Ensure directory exists
            tsv_path = self.xlsx_path.parent / 'import.tsv'
            self.xlsx_path.parent.mkdir(parents=True, exist_ok=True)
            df.to_csv(tsv_path, index=False, sep='\t')

            QMessageBox.information(
                self, 'Success',
                f'Successfully exported {len(df)} record(s) to:\n{tsv_path}'
            )

        except Exception as e:
            QMessageBox.critical(self, 'Error', f'Export TSV failed: {str(e)}')


def main():
    app = QApplication(sys.argv)
    window = TransactionImportApp()
    window.show()
    sys.exit(app.exec())


if __name__ == '__main__':
    main()
