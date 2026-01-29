# Excel Filter Dashboard

A Tkinter-based desktop application to load Excel files, apply advanced filters, sort data, paginate results, and manage visible columns.
This repository contains a single-file Python dashboard (`dashboard.py`) designed for internal or client-side data analysis.

---

## Features

- Load `.xlsx` and `.xls` Excel files
- Select and switch between sheets
- Multiple filters:
  - Text (contains, case-insensitive)
  - Date range (calendar-based)
  - List filter for low-cardinality columns
- Sorting by clicking column headers (ascending / descending)
- Pagination with configurable page size
- Column manager (reorder columns)
- Filtered column indicators
- Modal loading popup during heavy processing
- No external services required

---

## Requirements

- Python 3.9+ (recommended)
- Windows OS (for EXE build)
- Python packages:
  - pandas
  - tkcalendar
  - openpyxl
  - pyinstaller (for EXE build)

Install dependencies:

```bash
pip install pandas tkcalendar openpyxl pyinstaller
```

---

## Running the Application (Script Mode)

```bash
python dashboard.py
```

---

## Creating a Windows EXE from `dashboard.py`

Follow these steps carefully.

### 1. Install PyInstaller

```bash
pip install pyinstaller
```

Verify:

```bash
pyinstaller --version
```

---

### 2. Build the Executable

From the directory containing `dashboard.py`:

```bash
pyinstaller --onefile --windowed dashboard.py
```

Explanation:
- `--onefile` : Creates a single EXE
- `--windowed` : Prevents console window (Tkinter app)

---

### 3. Locate the EXE

After the build completes:

```
dist/dashboard.exe
```

This file is portable and can be shared.

---

## Common PyInstaller Fixes

### Missing tkcalendar at runtime

If the EXE fails due to `tkcalendar`, rebuild with:

```bash
pyinstaller --onefile --windowed --hidden-import=tkcalendar dashboard.py
```

---

### Antivirus False Positives

- Common with PyInstaller one-file EXEs
- Zip the EXE before sharing
- Add exception if required

---

## Project Structure

```
.
├── dashboard.py
├── README.md
└── dist/
    └── dashboard.exe
```

---

## Known Limitations

- Designed for moderate-size Excel files
- Treeview rendering is page-limited by design
- Not intended for concurrent multi-user access

---


