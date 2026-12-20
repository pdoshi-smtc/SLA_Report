from datetime import date

import pytest

from sla import fill, weeks
from sla.config import AV, AV_INPUT_ROWS, SC, SC_ROWS


def _zeros():
    return {r: 0.0 for r in SC_ROWS}, {r: 0.0 for r in AV_INPUT_ROWS}


def test_rebuild_periods_matches_existing_year(wb):
    for name in (SC["year"], SC["month"]):
        wb[name].cell(9, 46).value = None
    wb[AV["year"]].cell(12, 46).value = None
    fill.rebuild_periods(wb)
    assert wb[SC["year"]].cell(9, 46).value == 2.33
    assert wb[SC["month"]].cell(9, 46).value == 0.33
    assert wb[AV["year"]].cell(12, 46).value == 2.11


def test_month_restarts_on_new_month(wb):
    ws = wb[SC["week"]]
    sep = weeks.find_by_date(ws, date(2026, 9, 25))
    octo = weeks.find_by_date(ws, date(2026, 10, 2))
    sc, av = _zeros()
    sc[9] = 0.5
    fill.write_week(wb, sep, sc, av)
    sc[9] = 0.25
    fill.write_week(wb, octo, sc, av)
    assert wb[SC["month"]].cell(9, octo).value == 0.25
    assert wb[SC["qtr"]].cell(9, octo).value == 0.25
    assert wb[SC["year"]].cell(9, octo).value == pytest.approx(wb[SC["year"]].cell(9, sep).value + 0.25)


def test_year_restarts_on_new_year(wb):
    col = weeks.find_by_date(wb[SC["week"]], date(2026, 1, 2))
    sc, av = _zeros()
    sc[5] = 0.75
    fill.write_week(wb, col, sc, av)
    assert wb[SC["year"]].cell(5, col).value == 0.75


def test_restart_after_skipped_first_week_of_year(wb):
    ws = wb[SC["week"]]
    dec25 = weeks.find_by_date(ws, date(2026, 12, 25))
    jan8 = weeks.find_by_date(ws, date(2027, 1, 8))
    assert ws.cell(9, weeks.find_by_date(ws, date(2027, 1, 1))).value is None  # skipped week
    sc, av = _zeros()
    sc[9] = 2.0
    fill.write_week(wb, dec25, sc, av)
    sc[9] = 0.5
    fill.write_week(wb, jan8, sc, av)
    for name in (SC["month"], SC["qtr"], SC["year"]):
        assert wb[name].cell(9, jan8).value == 0.5, name


def test_restart_after_skipped_first_week_of_month(wb):
    ws = wb[SC["week"]]
    oct2 = weeks.find_by_date(ws, date(2026, 10, 2))
    oct9 = weeks.find_by_date(ws, date(2026, 10, 9))
    for r in SC_ROWS:
        ws.cell(r, oct2).value = None
    sc, av = _zeros()
    sc[9] = 0.25
    fill.write_week(wb, oct9, sc, av)
    assert wb[SC["month"]].cell(9, oct9).value == 0.25
    assert wb[SC["qtr"]].cell(9, oct9).value == 0.25


def test_av_group_averages():
    sc = {r: 0.0 for r in SC_ROWS}
    sc.update({9: 0.25, 11: 0.0833, 21: 1, 27: 2})
    avg = fill.av_group_averages(sc)
    assert avg[12] == 0.1111
    assert avg[15] == 1.0
    assert avg[17] == 2.0
    assert avg[11] == 0.0


def test_parse_hours_blank_is_zero_and_rejects_bad():
    assert fill.parse_hours({"sc_5": ""}, "sc", [5], 168) == {5: 0.0}
    assert fill.parse_hours({"sc_5": " 1.5 "}, "sc", [5], 168) == {5: 1.5}
    for bad in ("abc", "-1", "169"):
        with pytest.raises(ValueError, match="enter a number between 0 and 168"):
            fill.parse_hours({"sc_5": bad}, "sc", [5], 168)


def test_write_week_rounds_and_fills_av(wb):
    sc, av = _zeros()
    sc[9] = 0.123456
    av[20] = 6
    fill.write_week(wb, 98, sc, av)
    assert wb[SC["week"]].cell(9, 98).value == 0.1235
    assert wb[AV["week"]].cell(12, 98).value == round(0.123456 / 3, 4)
    assert wb[AV["week"]].cell(20, 98).value == 6.0
    assert wb[SC["month"]].cell(9, 98).value is not None
    assert fill.read_week(wb, 98)["sc"][9] == 0.1235
    assert fill.read_week(wb, 98)["av"][20] == 6.0
