from datetime import date

import pytest

from sla import extend, hours, weeks
from sla.config import PERIOD_SHEETS, SC
from sla.weeks import WeekNotFound


def test_week_end_formula():
    assert weeks.week_end(45, 2026) == date(2026, 11, 6)
    assert weeks.week_end(49, 2025) == date(2025, 12, 5)
    assert weeks.week_end(1, 2027) == date(2027, 1, 1)
    with pytest.raises(WeekNotFound):
        weeks.week_end(54, 2026)


def test_add_next_column_after_last(wb):
    from openpyxl.utils import get_column_letter as L
    ws_w, ws_m, ws_y = wb[SC["week"]], wb[SC["month"]], wb[SC["year"]]
    prev = weeks.week_columns(ws_w)[-1]
    assert prev.end == date(2028, 2, 25)
    new_end = extend.add_next_column(wb)
    assert new_end == date(2028, 3, 3)
    col = weeks.find_by_date(ws_w, new_end)
    assert col == prev.col + 1
    assert ws_w.cell(1, col).value == 168
    assert ws_m.cell(1, col).value == 3 * 24                      # new month: 1-3 March
    assert ws_y.cell(1, col).value == f"={L(prev.col)}1+168"
    assert ws_w.cell(2, col).value == f"={L(prev.col)}2+1"
    assert ws_w.cell(37, col).value == f'=IF({L(col)}5="","",1-({L(col)}5/{L(col)}1))'
    assert hours.column_hours(ws_y, col) == hours.column_hours(ws_y, prev.col) + 168


def test_ensure_week_extends_all_sheets(wb):
    target = date(2028, 4, 7)
    wc = weeks.ensure_week(wb, target)
    assert wc.end == target
    for name in PERIOD_SHEETS:
        assert weeks.find_by_date(wb[name], target) == wc.col, name


def test_ensure_week_too_far_raises(wb):
    with pytest.raises(WeekNotFound):
        weeks.ensure_week(wb, date(2030, 1, 4))


def test_month_hours_restart_value(wb):
    wc = weeks.ensure_week(wb, date(2028, 4, 7))
    assert hours.column_hours(wb[SC["month"]], wc.col) == 7 * 24   # 1-7 April 2028
    assert hours.column_hours(wb[SC["qtr"]], wc.col) == 7 * 24


def test_resolve_with_wb_extends(wb):
    wc = weeks.resolve_week(wb[SC["week"]], 9, 2028, wb=wb)
    assert wc.end == date(2028, 3, 3)
    wc2 = weeks.resolve_date(wb[SC["week"]], "03-08-2028", wb=wb)
    assert wc2.end == date(2028, 3, 10)
