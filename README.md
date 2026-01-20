A simple **Windows GUI** tool to calculate deal profit (USD/UAH), save deals to CSV, and generate an Excel report.

## Features
- GUI calculator (Tkinter)
- Currencies: **USD / UAH** (+ exchange rate for UAH)
- “Save to CSV” with validation (no accidental saves)
- “Excel report” button:
  - creates `deals_report.xlsx` if it doesn’t exist
  - updates the report from `deals.csv`
  - keeps the user’s formatting for data rows (style template from row 2)
  - opens the report automatically
- Friendly message if the Excel report is open (close and retry)

## Screenshots
![GUI](assets/gui.png)
![Excel Report](assets/report.png)

## Files
The app creates files in the same folder where it is launched:
- `deals.csv` — data storage (Excel-friendly `;` + UTF-8 BOM)
- `deals_report.xlsx` — Excel report

## Windows EXE
A Windows `.exe` build is available **on request**.

## Run from source (Windows)
Requirements:
- Python 3.10+ (you have 3.12+ — OK)

Install dependency:
```bash
python -m pip install openpyxl

Run:
python src/deal_gui.py

Notes for users

Workflow: Calculate → Save to CSV → Excel report

To keep your “beauty” formatting for data rows, format row 2 in deals_report.xlsx and save it.