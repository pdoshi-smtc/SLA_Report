from datetime import date

import pytest

from sla import downtime, rolling, weeks
from sla.config import AV, DOWNTIME_SHEET, SC
from sla.downtime import Incident

TODAY = date(2026, 12, 19)


def _val(wb, sheet, row, end):
    ws = wb[sheet]
    return ws.cell(row, weeks.find_by_date(ws, end)).value


def test_rolling_first_column_from_log(wb):
    rolling.rebuild_rolling(wb, TODAY)
    d = date(2026, 1, 2)                                   # the sheet's first column now
    assert _val(wb, SC["rolling"], 5, d) == 3.45
    assert _val(wb, SC["rolling"], 9, d) == 8.43
    assert _val(wb, SC["rolling"], 23, d) == 5.78
    assert _val(wb, AV["rolling"], 6, d) == 9.38
    assert _val(wb, AV["rolling"], 12, d) == 8.43
    assert _val(wb, AV["rolling"], 23, d) == 3.05
    assert _val(wb, AV["rolling"], 17, d) == 0


def test_rolling_weekly_sum(wb):
    rolling.rebuild_rolling(wb, TODAY)
    d = date(2026, 11, 6)
    assert _val(wb, SC["rolling"], 9, d) == 2.33
    assert _val(wb, SC["rolling"], 5, d) == 2.0


def test_rolling_premium_rule(wb):
    rolling.rebuild_rolling(wb, TODAY)
    assert _val(wb, AV["rolling"], 17, date(2026, 7, 31)) == 0
    assert _val(wb, AV["rolling"], 17, date(2026, 8, 7)) == 1.0


def test_rolling_ignores_logged_incident_in_covered_period(wb):
    rolling.rebuild_rolling(wb, TODAY)
    before = _val(wb, SC["rolling"], 13, date(2026, 11, 6))
    downtime.add_incident(wb[DOWNTIME_SHEET], Incident(date(2026, 3, 3), "x", "ES2", "", "", "P2", 5.0, "x"))
    rolling.rebuild_rolling(wb, TODAY)
    assert _val(wb, SC["rolling"], 13, date(2026, 11, 6)) == before


def test_rolling_future_columns_blank(wb):
    rolling.rebuild_rolling(wb, TODAY)
    assert _val(wb, SC["rolling"], 5, date(2026, 12, 25)) is None


def test_minus_12_months_clamps_leap_day():
    assert rolling.minus_12_months(date(2028, 2, 29)) == date(2027, 2, 28)
    assert rolling.minus_12_months(date(2026, 11, 6)) == date(2025, 11, 6)
