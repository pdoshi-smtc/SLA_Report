# SLA Report

A Flask web app for the weekly SLA report. It replaces the Excel workbook's VBA macros for
entering downtime, rolling up Month/Qtr/Year/Rolling 12 Months, and generating the SLA Output.

## Contents

- **`sla_app/`** — the Flask web app. See [`sla_app/README.md`](sla_app/README.md) for how to
  run it, its pages, and its tests.
- **`2026 SLA Report Spreadsheet_test1.xlsm`** — the original workbook, used to seed a new
  master on first run. Kept for reference; the app never changes it.

## Quick start

```powershell
cd "sla_app"
python -m pip install -r requirements.txt   # first time only
python app.py
```

Then open http://127.0.0.1:5000. See [`sla_app/README.md`](sla_app/README.md) for details.
