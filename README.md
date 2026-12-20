# Excel Data Entry Automation

A Python and Streamlit web application for automating structured Excel data entry, validation, duplicate prevention, bulk CSV importing, and formatted workbook exports.

---

## Project Overview

Manual spreadsheet maintenance is error-prone: typos in email addresses, missing required columns, duplicate rows, inconsistent date formats, and accidental overwrites of original workbooks quickly degrade data quality.

**Excel Data Entry Automation** solves these issues by providing a clean, guided web dashboard built with Streamlit, Pandas, and OpenPyXL. Users can upload `.xlsx` or `.xls` workbooks, switch between worksheets, enter records manually or via bulk CSV import with interactive column mapping, audit data integrity, and export a newly formatted `.xlsx` file without modifying the original source file.

---

## Problem Solved

- **Eliminates manual copy-paste errors** by enforcing required fields, email syntax, phone number format, and standardized ISO dates (`YYYY-MM-DD`).
- **Prevents duplicate records** using case-insensitive email matching across both existing worksheet rows and intra-batch CSV uploads.
- **Streamlines bulk onboarding** with interactive CSV-to-Excel column mapping and a pre-import validation review table.
- **Protects original files** by operating in memory and exporting to newly named, timestamped Excel files.
- **Produces presentation-ready spreadsheets** with styled green headers, auto-fitted column widths, date formatting, frozen headers, and AutoFilters.

---

## Features

- **Excel File Upload & Worksheet Selection**
  - Supports `.xlsx` (via OpenPyXL) and `.xls` (via `xlrd`).
  - Lists all worksheets in the workbook and previews active sheet data.
  - Handles missing, empty, or corrupted spreadsheets with clear error messages.
- **Automated Manual Data Entry**
  - Form supporting standard employee fields (`Full Name`, `Email Address`, `Phone Number`, `Department`, `Job Position`, `Registration Date`) as well as custom worksheet columns.
  - Validates required fields, email format, phone format, and dates before inserting.
  - Preserves all existing rows and other worksheets in the workbook.
- **Bulk CSV Import**
  - Upload `.csv` files and interactively map CSV columns to Excel columns (with smart auto-matching).
  - Pre-import review split into **Valid**, **Duplicate**, and **Invalid** tabs.
  - One-click import of validated rows only.
- **Data Validation & Audit**
  - Audits existing worksheets for missing fields, invalid emails/phones/dates, and duplicate emails.
  - Customizable validation rules for non-standard spreadsheets.
- **Professional Excel Export**
  - Downloads or saves a new `.xlsx` file without overwriting the original workbook.
  - Applies bold white-on-green headers, alternating row shading, auto-adjusted column widths, `yyyy-mm-dd` date cells, frozen header rows, and Excel AutoFilters.
- **Activity Summary & Dashboard**
  - Real-time KPI metrics: Existing Records, New Records Added, Duplicates Detected, Invalid Records, and Total After Import.
  - Department breakdown chart and session activity log.

---

## Technologies Used

- **Python 3.11+** (tested on Python 3.15.3)
- **Streamlit** — Interactive web dashboard and navigation
- **Pandas** — Tabular data loading, normalization, and transformation
- **OpenPyXL** — `.xlsx` reading, cell styling, date formatting, column sizing, and AutoFilters
- **xlrd** — Legacy `.xls` spreadsheet support
- **pathlib** — Safe cross-platform file and export path handling
- **pytest** — Automated unit and integration testing

---

## Project Structure

```text
excel-data-entry-automation/
│
├── .streamlit/
│   └── config.toml             # White and green theme configuration
├── app.py                      # Main Streamlit application and UI pages
├── requirements.txt            # Python dependencies
├── README.md                   # Project documentation
├── .gitignore                  # Git ignore rules
│
├── modules/
│   ├── __init__.py
│   ├── excel_handler.py        # .xlsx/.xls/CSV loading and template creation
│   ├── data_validator.py       # Single-record and batch validation rules
│   ├── data_entry.py           # Manual insertion, CSV mapping, and bulk import
│   └── export_handler.py       # Styled OpenPyXL export and safe output paths
│
├── sample_data/
│   ├── employees.xlsx          # Sample multi-sheet workbook (12 Employees, 4 Contractors)
│   └── employees.csv           # Sample CSV with valid, duplicate, and invalid rows
│
├── tests/
│   └── test_excel_automation.py # Automated test suite
│
└── screenshots/                # UI screenshots for documentation
```

---

## Installation Instructions

1. **Clone the repository**

   ```bash
   git clone https://github.com/esraabdi5005-cyber/excel_data_entray_automation_tool.git
   cd excel_data_entray_automation_tool
   ```

2. **Create and activate a virtual environment**

   On Windows (PowerShell):
   ```powershell
   python -m venv .venv
   .\.venv\Scripts\Activate.ps1
   ```

   On macOS / Linux:
   ```bash
   python3 -m venv .venv
   source .venv/bin/activate
   ```

3. **Install dependencies**

   ```bash
   pip install -r requirements.txt
   ```

---

## How to Run the Application

Start the Streamlit server from the project root:

```bash
streamlit run app.py
```

The application will open in your browser at `http://localhost:8501`.

### Running Automated Tests

```bash
pytest -v
```

---

## Example Workflow

1. **Load a Workbook**: Open **Upload Excel File** (or click **Load Sample Workbook** on the Dashboard) to load `sample_data/employees.xlsx` and select the `Employees` worksheet.
2. **Add a Record Manually**: Navigate to **Manual Data Entry**, fill in a new employee's details, and submit. Invalid emails or duplicate email addresses are blocked with clear error feedback.
3. **Bulk Import from CSV**: Go to **Bulk CSV Import**, upload or load `sample_data/employees.csv`, review the auto-mapped columns, and click **Validate & Review Records**. Inspect the **Valid (4)**, **Duplicates (2)**, and **Invalid (2)** tabs, then confirm importing the 4 valid records.
4. **Audit Data Quality**: Visit **Data Validation** to inspect the full worksheet against validation rules.
5. **Export Formatted Excel**: Open **Export Workbook** and download the styled `.xlsx` file or save a timestamped copy to `exports/`.

---

## Screenshots

> Add screenshots of your running dashboard in the `screenshots/` directory:
>
> - `screenshots/dashboard_overview.png` — Dashboard KPIs, preview table, and department chart
> - `screenshots/manual_data_entry.png` — Validated employee entry form
> - `screenshots/bulk_csv_import.png` — CSV column mapping and pre-import validation tabs
> - `screenshots/export_workbook.png` — Formatted Excel export summary
