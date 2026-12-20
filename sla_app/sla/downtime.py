"""Downtime Entries log: read / add / edit / delete incidents, and map them to sheet rows
(service rules ported from Update_All_Rolling_12_Months)."""
from copy import copy
from dataclasses import dataclass
from datetime import date, datetime

from . import config

PRIORITIES = ["P1", "P2", "P3", "P4"]
SERVICES = ["Data", "SMS", "Voice"]
IMPACT_OPTIONS = [
    "ALL SC", "ADV", "ES1", "ES2", "ES3", "ES4", "ES5", "Premium Service",
    "AirVantage Platform", "SIM and Connectivity Management", "Device Management",
    "AirVantage UI / API", "Cloud Connector Data Push", "Carrier+ NAM", "Carrier+ EMEA",
    "Broadband Access", "ALMS", "AMM",
]

_FIELDS = {"SERVICE IMPACT": "impact", "SERVICES": "services", "TICKET #": "ticket",
           "PRIORITY": "priority", "CULPABLE": "culpable"}


@dataclass
class Incident:
    date: date
    title: str
    impact: str
    services: str
    ticket: str
    priority: str
    duration: float
    culpable: str
    row: int | None = None


def clean_text(s) -> str:
    t = str(s or "").upper()
    for ch in (" ", "\r", "\n", "?"):
        t = t.replace(ch, " ")
    while "  " in t:
        t = t.replace("  ", " ")
    return t.strip()


def _as_date(v):
    if isinstance(v, datetime):
        return v.date()
    return v if isinstance(v, date) else None


def _header_map(ws, row: int) -> dict:
    cols = {"title": 3}
    for c in range(2, ws.max_column + 1):
        h = clean_text(ws.cell(row, c).value)
        if h in _FIELDS:
            cols[_FIELDS[h]] = c
        elif h.startswith("DURATION"):
            cols["duration"] = c
    cols["last"] = max(v for v in cols.values())
    return cols


def _tables(ws) -> list[tuple[int, dict]]:
    return [(r, _header_map(ws, r)) for r in range(1, ws.max_row + 1)
            if clean_text(ws.cell(r, 2).value) == "DATE"]


def _table_for_row(ws, row: int) -> dict:
    owner = {"title": 3, "impact": 4, "duration": 7, "last": 8}
    for hr, cols in _tables(ws):
        if hr < row:
            owner = cols
    return owner


def read_incidents(ws) -> list[Incident]:
    incs = []
    cols = {"title": 3, "impact": 4, "duration": 7, "last": 8}
    for r in range(1, ws.max_row + 1):
        if clean_text(ws.cell(r, 2).value) == "DATE":
            cols = _header_map(ws, r)
            continue
        d = _as_date(ws.cell(r, 2).value)
        dur = ws.cell(r, cols["duration"]).value if "duration" in cols else None
        impact = ws.cell(r, cols["impact"]).value if "impact" in cols else None
        if d is None or not isinstance(dur, (int, float)) or not clean_text(impact):
            continue

        def get(key):
            v = ws.cell(r, cols[key]).value if key in cols else None
            return "" if v is None else str(v).strip()

        incs.append(Incident(date=d, title=get("title"), impact=str(impact).strip(), services=get("services"),
                             ticket=get("ticket"), priority=get("priority"), duration=float(dur),
                             culpable=get("culpable"), row=r))
    return incs


def remove_incidents_before(ws, cutoff: date) -> int:
    """Delete every Downtime Entries row dated before `cutoff`. If that empties a whole table
    (e.g. the 2025 table), its header and any other row in it (such as an "Average" summary
    row) are deleted too. Returns how many incidents were removed."""
    tables = _tables(ws)
    bounds = [(hr, (tables[i + 1][0] - 1) if i + 1 < len(tables) else ws.max_row)
              for i, (hr, _) in enumerate(tables)]
    removed = 0
    for start, end in reversed(bounds):          # later tables first: earlier row numbers stay valid
        dated = [(r, d) for r in range(start, end + 1) if (d := _as_date(ws.cell(r, 2).value)) is not None]
        old_rows = [r for r, d in dated if d < cutoff]
        if not old_rows:
            continue
        removed += sum(1 for i in read_incidents(ws) if i.row in old_rows)
        if len(old_rows) == len(dated):           # every dated row in the table is old: drop it whole
            ws.delete_rows(start, end - start + 1)
        else:
            for r in sorted(old_rows, reverse=True):
                ws.delete_rows(r, 1)
    return removed


def tidy_impact(text) -> str:
    """Bulleted / multi-line Service Impact -> one comma-separated line, no bullets."""
    s = str(text or "").replace("\u2022", "\n").replace("\r", "\n")
    parts = [x.strip(" -\t") for x in s.split("\n")]
    return ", ".join(x for x in parts if x)


def tidy_impacts(ws) -> int:
    """Rewrite every bulleted Service Impact cell in Downtime Entries; returns how many."""
    n = 0
    cols = {"impact": 4}
    for r in range(1, ws.max_row + 1):
        if clean_text(ws.cell(r, 2).value) == "DATE":
            cols = _header_map(ws, r)
            continue
        if "impact" not in cols:
            continue
        c = ws.cell(r, cols["impact"])
        if isinstance(c.value, str) and ("\u2022" in c.value or "\n" in c.value.strip()):
            c.value = tidy_impact(c.value)
            n += 1
    return n


def _services(inc) -> tuple[bool, bool, bool]:
    t = clean_text(inc.services)
    flags = ("DATA" in t, "SMS" in t, "VOICE" in t)
    return flags if any(flags) else (True, True, True)


def _has(impact: str, *names: str) -> bool:
    return any(n in impact for n in names)


_SC_NAMED = [(("ADV", "ADVANCED"), 0), (("ES1", "ESSENTIALS1"), 1), (("ES2", "ESSENTIALS2"), 2),
             (("ES3", "ESSENTIALS3"), 3), (("ES4", "ESSENTIALS4"), 4), (("ES5", "ESSENTIALS5"), 5),
             (("PREMIUM SERVICE",), 6)]


def sc_hits(inc) -> dict[int, float]:
    impact = clean_text(inc.impact)
    flags = _services(inc)
    groups = range(7) if "ALL SC" in impact else [g for names, g in _SC_NAMED if _has(impact, *names)]
    hits = {}
    for g in groups:
        rows = config.SC_GROUPS[g][1]
        for row, hit in zip(rows, flags):
            if hit:
                hits[row] = hits.get(row, 0.0) + inc.duration
    return hits


_AV_PLATFORM = [(("AIRVANTAGE PLATFORM",), 4), (("SIM AND CONNECTIVITY MANAGEMENT",), 5),
                (("DEVICE MANAGEMENT",), 6), (("AIRVANTAGE UI / API", "AIRVANTAGE UI/API"), 7),
                (("CLOUD CONNECTOR DATA PUSH",), 8)]
_AV_GROUPS = [(("ADV",), 11), (("ES1", "ESSENTIALS1"), 12), (("ES2", "ESSENTIALS2"), 13),
              (("ES3", "ESSENTIALS3"), 14), (("ES4", "ESSENTIALS4"), 15), (("ES5", "ESSENTIALS5"), 16),
              (("PREMIUM SERVICE",), 17)]
_AV_OTHER = [(("CARRIER+ NAM", "CARRIER + NAM"), 19), (("CARRIER+ EMEA", "CARRIER + EMEA"), 20),
             (("BROADBAND ACCESS",), 21), (("ALMS",), 22), (("AMM", "AIRLINK MOBILITY MANAGER"), 23)]
_DATA_ONLY_AV = {15, 17}


def av_hits(inc, col_end: date) -> dict[int, float]:
    impact = clean_text(inc.impact)
    hits = {}

    def add(row, hours):
        if hours > 0:
            hits[row] = hits.get(row, 0.0) + hours

    for names, row in _AV_PLATFORM:
        if _has(impact, *names):
            add(row, inc.duration)

    has_data, has_sms, has_voice = _services(inc)

    def group(row):
        if row == 17 and col_end < config.PREMIUM_ROLLING_START:
            return
        share = (1.0 if has_data else 0.0) if row in _DATA_ONLY_AV else (has_data + has_sms + has_voice) / 3
        add(row, inc.duration * share)

    if "ALL SC" in impact:
        for row in (11, 12, 13, 14, 15, 16, 17):
            group(row)
        return hits
    for names, row in _AV_GROUPS:
        if _has(impact, *names):
            group(row)
    for names, row in _AV_OTHER:
        if _has(impact, *names):
            add(row, inc.duration)
    return hits


def _write(ws, row: int, cols: dict, inc: Incident) -> None:
    ws.cell(row, 2).value = datetime(inc.date.year, inc.date.month, inc.date.day)
    for key in ("title", "impact", "services", "ticket", "priority", "culpable"):
        if key in cols:
            ws.cell(row, cols[key]).value = getattr(inc, key) or None
    ws.cell(row, cols["duration"]).value = round(float(inc.duration), 4)
    ws.cell(row, cols["duration"]).number_format = config.FMT_HOURS


def add_incident(ws, inc: Incident) -> int:
    header, cols = _tables(ws)[-1]
    last = header
    for r in range(header + 1, ws.max_row + 1):
        if any(ws.cell(r, c).value not in (None, "") for c in range(2, cols["last"] + 1)):
            last = r
    row = last + 1
    if last > header:
        for c in range(2, cols["last"] + 1):
            src = ws.cell(last, c)
            if src.has_style:
                ws.cell(row, c)._style = copy(src._style)
    _write(ws, row, cols, inc)
    return row


def row_has_services(ws, row: int) -> bool:
    """False for rows in a table without a Services column (the 2025 layout)."""
    return "services" in _table_for_row(ws, row)


def update_incident(ws, row: int, inc: Incident) -> None:
    _write(ws, row, _table_for_row(ws, row), inc)


def delete_incident(ws, row: int) -> None:
    for c in range(2, _table_for_row(ws, row)["last"] + 1):
        ws.cell(row, c).value = None
