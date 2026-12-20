from datetime import date

import pytest

from sla import hours, weeks
from sla.config import AV, SC
from sla.weeks import WeekCol, WeekNotFound


def test_resolve_week_2026_45(wb):
    assert weeks.resolve_week(wb[SC["week"]], 45, 2026) == WeekCol(46, 45, date(2026, 11, 6))


def test_resolve_week_repeated_numbers(wb):
    assert weeks.resolve_week(wb[SC["week"]], 10, 2026).col == 11
    assert weeks.resolve_week(wb[SC["week"]], 10, 2027).col == 63


def test_resolve_week_year_boundary(wb):
    assert weeks.resolve_week(wb[SC["week"]], 1, 2027).end == date(2027, 1, 1)


def test_resolve_date_inside_week(wb):
    assert weeks.resolve_date(wb[SC["week"]], "11-04-2026").col == 46
    assert weeks.resolve_date(wb[SC["week"]], "12-19-2026").end == date(2026, 12, 25)


@pytest.mark.parametrize("call", [
    lambda ws: weeks.resolve_week(ws, 60, 2026),
    lambda ws: weeks.resolve_date(ws, "13-01-2026"),
    lambda ws: weeks.resolve_date(ws, "01-01-2030"),
])
def test_resolve_errors(wb, call):
    with pytest.raises(WeekNotFound):
        call(wb[SC["week"]])


def test_column_hours(wb):
    assert hours.column_hours(wb[SC["week"]], 46) == 168
    assert hours.column_hours(wb[SC["month"]], 46) == 144
    assert hours.column_hours(wb[SC["qtr"]], 46) == 888
    assert hours.column_hours(wb[SC["year"]], 46) == 7440
    assert hours.column_hours(wb[SC["rolling"]], 46) == 8760
    assert hours.column_hours(wb[AV["month"]], 46) == 144
