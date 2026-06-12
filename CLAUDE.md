# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## Project Overview

**mm_import** is a personal finance data import tool designed to process and standardize transaction data from multiple sources (bank statements, credit cards, etc.) into a unified format. The goal is to build a PyQt6-based UI (`mm_input.py`) that allows multi-line text input for financial transactions and automatically categorizes them using lookup tables.

**Current Status**: Core scripts exist (`mm_import.py`, `mm_txt2xlsx.py`) and the PyQt6 UI (`mm_input.py`) has been implemented.

## Architecture

### Core Files & Responsibilities

- **`mm_import.py`** (main import processor)
  - Reads transaction data from `import.xlsx`
  - Performs account and category mapping using lookup tables (`account_replacement.xlsx`)
  - Handles account aliasing (e.g., 'mma' → '永豐信用卡')
  - Detects transaction direction (Income/Expense) based on amount sign
  - Outputs processed data to both `import.xlsx` and `import.tsv`
  - Two modes: (1) batch processing with prompts, (2) single-record insertion via CLI args

- **`mm_txt2xlsx.py`** (text format converter)
  - Parses text format bank statements (pattern: date pairs and transaction details)
  - Extracts amounts from text using regex
  - Converts to DataFrame and exports as xlsx/tsv

- **`mm_input.py`** (PyQt6 GUI application)
  - **Transaction Import Section** (top half):
    - Multi-line text inputs for Date, Note, and Amount
    - Each line creates one transaction record
    - Category dropdown (loaded from `credit_card.list`)
    - All records added in a batch share the same category
    - "Export import.xlsx" button appends records to existing import.xlsx
  - **Mapping Table Editor** (bottom half):
    - Reads and edits `account_replacement.xlsx` mapping tables
    - Category dropdown to select field name (其他, 紅利, 食物, etc.)
    - Text input + "Add" button to insert new values into the selected field
    - "Export mapping table" button to save changes to account_replacement.xlsx

### Data Files (Lookup Tables)

- **`account_replacement.xlsx`** (reference mapping table)
  - Sheets: '帳戶' (accounts), '科目' (categories), 'Note' (note mappings)
  - Maps user keywords to standardized account/category/note names
  - Used by `ret_key()` and `ret_keyinnote()` functions for lookups

- **`credit_card.list`** (placeholder)
  - Mentioned in README as source for Category combolist in future UI
  - Currently unused; will be populated in PyQt6 implementation

- **`import.xlsx` / `import.tsv`** (working files)
  - Input source for `mm_import.py` and output destination
  - Standard schema: Date, Account, Category, Subcategory, Note, Amount, Income/Expense, Description

### Key Data Processing Functions

- `ret_key(dft, string)` — Looks up a string in the account/category dictionary, returns standardized key or original string
- `ret_keyinnote(dft, string)` — Searches for partial matches in note data, returns the field name if found

## Development Setup

### Dependencies

All dependencies are listed in `requirements.txt`:
```
pandas>=1.3.0
numpy>=1.21.0
PyQt6>=6.0.0
openpyxl>=3.0.0
```

Install with:
```powershell
pip install -r requirements.txt
```

Or manually:
```powershell
pip install pandas numpy PyQt6 openpyxl
```

### Running Scripts

**Launch the GUI application (recommended):**
```powershell
python mm_input.py
```
Opens a PyQt6 window with two sections:
1. **Transaction Import**: Multi-line input for Date/Note/Amount, category selection, export to import.xlsx
2. **Mapping Editor**: Add new category values, export mapping table to account_replacement.xlsx

**Process existing `import.xlsx` (CLI):**
```powershell
python mm_import.py
```
Prompts for account keyword, processes all rows, outputs to `import.xlsx` and `import.tsv`.

**Add single transaction from CLI:**
```powershell
python mm_import.py '<account>' '<category>' '<amount>' '<note>'
```
Inserts into `import_daily.tsv` using lookup mappings.

**Convert text format statements (CLI):**
```powershell
python mm_txt2xlsx.py
```
Reads from `import.txt` (hardcoded path), outputs to `import.xlsx` and `import.tsv`.

## Important Notes

- **Path handling**: Scripts use OS detection (`os.name=='nt'`) to choose paths: `w:/` on Windows, `/volume1/aria2` on Linux (likely a NAS)
- **Hardcoded paths**: Both scripts have hardcoded mount paths; will need adjustment for local development
- **Data conversions**: Amount is always stored as positive; Income/Expense flag determines direction; zero amounts default to '其他' (Other) category
- **Character encoding**: Files use traditional Chinese; all lookups are case-insensitive
- **No tests yet**: No test suite exists; manual testing with sample data files required
