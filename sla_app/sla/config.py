"""Sheet names, row maps and business constants for the SLA workbook."""
from datetime import date, timedelta
from pathlib import Path

APP_DIR = Path(__file__).resolve().parents[1]
# Used only to build data/master.xlsx the first time (store.init_master is a no-op once it
# exists, which it does here - the repo tracks the current master as the live reference copy).
SOURCE_XLSM = APP_DIR / "tests" / "fixtures" / "sample.xlsm"
DATA_DIR = APP_DIR / "data"
MASTER_PATH = DATA_DIR / "master.xlsx"
BACKUP_DIR = DATA_DIR / "backups"

SC = {
    "week": "1. Week SC SA",
    "month": "2. Month SC SA",
    "qtr": "2. Qtr SC SA",
    "year": "3. Year SC SA",
    "rolling": "4. Rolling 12 Mo SC SA",
}
AV = {
    "week": "1. Week AV and Other SA",
    "month": "2. Month AV and Other SA (REV)",
    "qtr": "2. Qtr AV and Other SA (REV)",
    "year": "3. Year AV and Other SA",
    "rolling": "4. Rolling 12 Mos AV and Other ",  # trailing space is part of the name
}
PERIOD_SHEETS = [*SC.values(), *AV.values()]
DOWNTIME_SHEET = "Downtime Entries"
OUTPUT_SHEET = "SLA Output"

# (label, rows) - rows are DATA, SMS, VOICE in that order; ES4 and Premium are DATA only
SC_GROUPS = [
    ("ADVANCED", [5, 6, 7]),
    ("ESSENTIALS1", [9, 10, 11]),
    ("ESSENTIALS2", [13, 14, 15]),
    ("ESSENTIALS3", [17, 18, 19]),
    ("ESSENTIALS4", [21]),
    ("ESSENTIALS5", [23, 24, 25]),
    ("Premium Services", [27]),
]
SC_ROWS = [5, 6, 7, 9, 10, 11, 13, 14, 15, 17, 18, 19, 21, 23, 24, 25, 27]
SC_AVAIL_ROWS = range(33, 60)

AV_INPUT_ROWS = {
    4: "AirVantage Platform",
    5: "SIM and Connectivity Management",
    6: "Device Management",
    7: "AirVantage UI / API",
    8: "Cloud Connector Data Push",
    19: "Carrier+ NAM",
    20: "Carrier+ EMEA",
    21: "Broadband Access",
    22: "ALMS",
    23: "AirLink Mobility Manager",
}
# AV group row -> SC week rows it averages
AV_GROUP_SOURCES = {11: [5, 6, 7], 12: [9, 10, 11], 13: [13, 14, 15], 14: [17, 18, 19],
                    15: [21], 16: [23, 24, 25], 17: [27]}
AV_ROWS = [4, 5, 6, 7, 8, 11, 12, 13, 14, 15, 16, 17, 19, 20, 21, 22, 23]
AV_AVAIL_ROWS = range(33, 53)

GREEN_MIN = 0.9994
ORANGE_MIN = 0.9989
PREMIUM_ROLLING_START = date(2026, 8, 1)
FIRST_WEEK = date(2026, 1, 2)  # first week column: week 1 of 2026 (Fri, the week containing 1 Jan 2026)
COVERAGE_START = FIRST_WEEK - timedelta(days=6)  # incidents before this have no week column
TEMPLATE_WEEK = date(2027, 2, 26)  # last column of the original workbook (BN): the look to copy
LAST_WEEK = date(2028, 2, 25)  # master is pre-built through the last week of Feb 2028

FMT_HOURS = "0.0000"
FMT_PCT = "0.0000%"
