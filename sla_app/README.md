# SLA Report web app

This is a local web tool for the weekly SLA report. It replaces the three VBA macros.

## Run it
```powershell
cd "c:\Semetch\SLA Macro\sla_app"
python -m pip install -r requirements.txt   # first time only
python app.py
```
Then open http://127.0.0.1:5000 in your browser. Press `Ctrl+C` in the terminal to stop it.

`data/master.xlsx` is the live workbook and is tracked in this repo as the current reference
copy, so it's already there after a clone - the app uses it directly. The master's
Week/Month/Qtr/Year/Rolling sheets start at week 1 of 2026 (w/e 01-02-2026) and run through the
last week of February 2028 (w/e 02-25-2028); later weeks are added automatically when you pick
them.

Weeks up to today are always filled: a week you haven't entered counts as 0 h downtime. Weeks after today stay blank, including their availability %, until they arrive. Every SERVICE AVAILABILITY % cell keeps its formula and also stores its calculated value, so the numbers show even in Excel's Protected View.

Every save first puts a backup in `data/backups/` (not tracked in git), and the last 20 are kept.

## Pages
- **Enter Week Data:** choose a week, either by week number + year or by picking any day of it from the calendar, and type the downtime hours. Saving recalculates the Month, Qtr, Year and Rolling 12 Months sheets. Weeks after the workbook's last column are added automatically.
- **Enter Week Data** also lists the Downtime Entries logged for the chosen week, with the hours each one puts on each row, so you can cross-check. Saving replaces the week's values; it never adds to them.
- **Downtime Entries:** the incident log. Adding an incident puts its hours into its week, so Month, Qtr, Year and Rolling update too. Editing replaces the old hours with the new ones, and deleting takes them out. Incidents dated before 12-27-2025 have no week, so they feed Rolling 12 Months directly. The **Rebuild all weeks from incidents** button (also on the Workbook page) throws away every week's hours and rebuilds them from the whole log — use it after an upload whose week hours are wrong or all 0.
- **SLA Output:** shows the colour-coded availability for a week and saves the *SLA Output* sheet into the workbook.
- **Workbook:** to edit the master by hand, download it, change it in Excel, and upload it here. It replaces the master after a backup and gets the same clean-up as always. A file missing any of the required sheets is rejected, and nothing changes.
- **Download Excel:** downloads the current workbook as .xlsx.

If a save reports "Close the workbook in Excel", close `master.xlsx` in Excel and try again.

## Tests
```powershell
python -m pytest -q
```
