"""Rolling 12 Months: trailing-12-month sum of the weekly hours, plus logged incidents
dated before the week sheets begin (COVERAGE_START)."""
import calendar
from datetime import date

from . import config
from .downtime import av_hits, read_incidents, sc_hits
from .weeks import week_columns


def minus_12_months(d: date) -> date:
    y = d.year - 1
    return date(y, d.month, min(d.day, calendar.monthrange(y, d.month)[1]))


def _num(v):
    return float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else 0.0


def _rebuild(wb, sheets: dict, rows: list[int], hits_fn, incidents, today: date, is_av: bool) -> None:
    week = wb[sheets["week"]]
    roll = wb[sheets["rolling"]]
    weekly = [(wc.end, {r: _num(week.cell(r, wc.col).value) for r in rows}) for wc in week_columns(week)]
    early = [i for i in incidents if i.date < config.COVERAGE_START]

    for rc in week_columns(roll):
        d = rc.end
        if d > today:
            for r in rows:
                roll.cell(r, rc.col).value = None
            continue
        start = minus_12_months(d)
        totals = dict.fromkeys(rows, 0.0)
        for end, vals in weekly:
            if start < end <= d:
                for r in rows:
                    totals[r] += vals[r]
        for inc in early:
            if start < inc.date <= d:
                for r, h in hits_fn(inc, d).items():
                    if r in totals:
                        totals[r] += h
        if is_av and d < config.PREMIUM_ROLLING_START:
            totals[17] = 0.0
        for r in rows:
            c = roll.cell(r, rc.col)
            c.value = round(totals[r], 4)
            c.number_format = config.FMT_HOURS


def rebuild_rolling(wb, today: date) -> None:
    incidents = read_incidents(wb[config.DOWNTIME_SHEET])
    _rebuild(wb, config.SC, config.SC_ROWS, lambda inc, d: sc_hits(inc), incidents, today, False)
    _rebuild(wb, config.AV, config.AV_ROWS, av_hits, incidents, today, True)
