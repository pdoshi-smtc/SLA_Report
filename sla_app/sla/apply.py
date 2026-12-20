"""Put a logged incident's hours into (or take them out of) the week it falls in.

The incident is split over the week-sheet rows with the same service rules the Rolling macro
used (`downtime.sc_hits` / `downtime.av_hits`). AV group rows (Advanced..Premium) are then
re-derived as the average of the SC rows, exactly as when hours are typed on Enter Week Data.
Callers rebuild Month/Qtr/Year and Rolling afterwards.
"""
from datetime import date, timedelta

from . import config
from .downtime import av_hits, sc_hits
from .fill import LABELS, av_group_averages
from .weeks import ensure_week

_ANY_DATE = date(9999, 1, 1)  # av_hits only date-gates group rows, which are derived here


def _num(v) -> float:
    return float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else 0.0


def week_end_for(d: date) -> date:
    return d + timedelta(days=(4 - d.weekday()) % 7)


def _av_direct_hits(inc) -> dict[int, float]:
    return {r: h for r, h in av_hits(inc, _ANY_DATE).items() if r not in config.AV_GROUP_SOURCES}


def contributions(inc) -> list[tuple[str, float]]:
    """(row label, hours) the incident puts on the week sheets, for display."""
    rows = [(LABELS["sc"][r], round(h, 4)) for r, h in sorted(sc_hits(inc).items())]
    rows += [(config.AV_INPUT_ROWS[r], round(h, 4)) for r, h in sorted(_av_direct_hits(inc).items())]
    return rows


def apply_incident(wb, inc, sign: int) -> None:
    """sign=+1 adds the incident's hours to its week, -1 removes them (never below 0)."""
    if inc.date < config.COVERAGE_START:
        return  # no week column: these incidents feed Rolling straight from the log
    col = ensure_week(wb, week_end_for(inc.date)).col
    sc_ws, av_ws = wb[config.SC["week"]], wb[config.AV["week"]]

    def bump(ws, row, hours):
        c = ws.cell(row, col)
        c.value = max(0.0, round(_num(c.value) + sign * hours, 4))
        c.number_format = config.FMT_HOURS

    for row, hours in sc_hits(inc).items():
        bump(sc_ws, row, hours)
    for row, hours in _av_direct_hits(inc).items():
        bump(av_ws, row, hours)
    sc = {r: _num(sc_ws.cell(r, col).value) for r in config.SC_ROWS}
    for row, v in av_group_averages(sc).items():
        av_ws.cell(row, col).value = v
        av_ws.cell(row, col).number_format = config.FMT_HOURS


def rebuild_from_log(wb, today: date) -> int:
    """Throw away every week's hours and rebuild them from all Downtime Entries.

    Weeks up to today with no incident become 0; later weeks stay blank unless an incident
    falls in them. Returns how many incidents were applied. Callers rebuild the periods."""
    from .downtime import read_incidents  # local: downtime imports nothing from here
    from .fill import fill_to_today
    from .weeks import week_columns

    sc_ws, av_ws = wb[config.SC["week"]], wb[config.AV["week"]]
    for wc in week_columns(sc_ws):
        for r in config.SC_ROWS:
            sc_ws.cell(r, wc.col).value = None
        for r in config.AV_ROWS:
            av_ws.cell(r, wc.col).value = None
    incidents = [i for i in read_incidents(wb[config.DOWNTIME_SHEET]) if i.date >= config.COVERAGE_START]
    for inc in incidents:
        apply_incident(wb, inc, +1)
    fill_to_today(wb, today)
    return len(incidents)


def incidents_in_week(incidents, end: date) -> list:
    return [i for i in incidents if end - timedelta(days=6) <= i.date <= end]
