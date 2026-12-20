from datetime import date

import pytest

from sla import apply, fill, weeks
from sla.config import AV, SC
from sla.downtime import Incident

WEEK_END = date(2026, 12, 18)


def _inc(impact, duration, services="", d=date(2026, 12, 16), title="t"):
    return Incident(date=d, title=title, impact=impact, services=services, ticket="GNOC-1",
                    priority="P2", duration=duration, culpable="SMTC")


@pytest.fixture
def ready(wb):
    fill.fill_to_today(wb, date(2026, 12, 19))          # past weeks hold 0 like in the app
    return wb


def _cell(wb, sheet, row):
    ws = wb[sheet]
    return ws.cell(row, weeks.find_by_date(ws, WEEK_END)).value


def test_add_puts_hours_into_its_week(ready):
    apply.apply_incident(ready, _inc("ES1", 0.5, "Data"), +1)
    assert _cell(ready, SC["week"], 9) == 0.5
    assert _cell(ready, SC["week"], 10) == 0
    assert _cell(ready, AV["week"], 12) == round(0.5 / 3, 4)        # AV group = SC average


def test_av_platform_and_carrier_rows(ready):
    apply.apply_incident(ready, _inc("AirVantage Platform, Carrier+ EMEA", 1.25), +1)
    assert _cell(ready, AV["week"], 4) == 1.25
    assert _cell(ready, AV["week"], 20) == 1.25
    assert _cell(ready, SC["week"], 5) == 0


def test_all_sc_hits_every_group(ready):
    apply.apply_incident(ready, _inc("ALL SC", 0.2), +1)
    for r in (5, 6, 7, 9, 21, 25, 27):
        assert _cell(ready, SC["week"], r) == 0.2
    assert _cell(ready, AV["week"], 17) == 0.2


def test_edit_replaces_old_hours(ready):
    old, new = _inc("ES1", 0.5, "Data"), _inc("ES2", 0.75, "Voice")
    apply.apply_incident(ready, old, +1)
    apply.apply_incident(ready, old, -1)
    apply.apply_incident(ready, new, +1)
    assert _cell(ready, SC["week"], 9) == 0
    assert _cell(ready, SC["week"], 15) == 0.75


def test_delete_never_goes_below_zero(ready):
    apply.apply_incident(ready, _inc("ES3", 2.0, "SMS"), -1)
    assert _cell(ready, SC["week"], 18) == 0


def test_month_year_rolling_follow(ready):
    apply.apply_incident(ready, _inc("ES1", 0.5, "Data"), +1)
    fill.rebuild_periods(ready)
    assert _cell(ready, SC["month"], 9) == pytest.approx(0.5)
    from sla import rolling
    rolling.rebuild_rolling(ready, date(2026, 12, 19))
    before = _cell(ready, SC["rolling"], 9)
    apply.apply_incident(ready, _inc("ES1", 0.5, "Data"), -1)
    fill.rebuild_periods(ready)
    rolling.rebuild_rolling(ready, date(2026, 12, 19))
    assert _cell(ready, SC["rolling"], 9) == pytest.approx(before - 0.5)


def test_incident_before_coverage_does_not_touch_weeks(ready):
    snapshot = [ready[SC["week"]].cell(r, 2).value for r in (5, 9)]
    apply.apply_incident(ready, _inc("ALL SC", 3.0, d=date(2025, 6, 30)), +1)
    assert [ready[SC["week"]].cell(r, 2).value for r in (5, 9)] == snapshot


def test_week_contributions_lists_rows(ready):
    rows = apply.contributions(_inc("ES1, Carrier+ NAM", 0.3, "Data"))
    assert ("ESSENTIALS1 DATA", 0.3) in rows
    assert ("Carrier+ NAM", 0.3) in rows


def test_rebuild_from_log_replaces_week_hours_with_all_incidents(ready):
    from sla.config import DOWNTIME_SHEET
    from sla.downtime import add_incident
    ws_sc = ready[SC["week"]]
    col = weeks.find_by_date(ws_sc, WEEK_END)
    ws_sc.cell(5, col).value = 9.0                       # a wrong hand-typed value
    add_incident(ready[DOWNTIME_SHEET], _inc("ES1", 0.5, "Data"))
    add_incident(ready[DOWNTIME_SHEET], _inc("ES1", 0.25, "Data", d=date(2026, 12, 14)))
    apply.rebuild_from_log(ready, date(2026, 12, 19))
    assert _cell(ready, SC["week"], 9) == 0.75           # both incidents of the week
    assert _cell(ready, SC["week"], 5) == 0               # wrong value replaced
    assert _cell(ready, AV["week"], 12) == round(0.75 / 3, 4)
