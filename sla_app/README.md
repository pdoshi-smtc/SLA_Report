# SLA Report web app

This is a local web tool for the weekly SLA report. It replaces the three VBA macros.

## Run it
```powershell
cd "c:\Semetch\SLA Macro\sla_app"
python -m pip install -r requirements.txt   # first time only
python app.py
```
Then open http://127.0.0.1:5000 in your browser. Press `Ctrl+C` in the terminal to stop it.

On first run the app copies `2026 SLA Report Spreadsheet_test1.xlsm` to `data/master.xlsx`. The original file is never changed. The master runs through the last week of February 2028 (w/e 02-25-2028); later weeks are added automatically when you pick them.

Weeks up to today are always filled: a week you haven't entered counts as 0 h downtime. Weeks after today stay blank, including their availability %, until they arrive. Every SERVICE AVAILABILITY % cell keeps its formula and also stores its calculated value, so the numbers show even in Excel's Protected View.

Every save first puts a backup in `data/backups/`, and the last 20 are kept.

## Pages
- **Enter Week Data:** choose a week, either by week number + year or by picking any day of it from the calendar, and type the downtime hours. Saving recalculates the Month, Qtr, Year and Rolling 12 Months sheets. Weeks after the workbook's last column are added automatically.
- **Downtime Entries:** the incident log. Add, edit and delete incidents, and filter or sort past ones. Incidents dated before 11-29-2025 feed Rolling 12 Months. From that date on, Rolling comes from the weekly hours.
- **SLA Output:** shows the colour-coded availability for a week and saves the *SLA Output* sheet into the workbook.
- **Download Excel:** downloads the current workbook as .xlsx.

If a save reports "Close the workbook in Excel", close `master.xlsx` in Excel and try again.

## Tests
```powershell
python -m pytest -q
```
