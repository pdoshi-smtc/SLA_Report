from datetime import date

import openpyxl
import pytest

from sla import store, weeks
from sla.config import AV, PERIOD_SHEETS, SC


def test_init_master_fills_overall_rows(wb):
    for name in SC.values():
        ws = wb[name]
        assert ws["B33"].value == '=IFERROR(AVERAGE(B37,B41,B45,B49,B53,B55,B59),"")', name
        assert ws["B34"].value == '=IFERROR(AVERAGE(B38,B42,B46,B50,B56),"")', name
        assert ws["B35"].value == '=IFERROR(AVERAGE(B39,B43,B47,B51,B57),"")', name
    for name in AV.values():
        assert wb[name]["C39"].value == '=IFERROR(AVERAGE(C40:C46),"")', name


def test_saved_workbook_carries_calculated_values(master, tmp_path):
    from sla import fill
    wb = store.load(master)
    fill.fill_to_today(wb, date(2026, 12, 19))       # the app does this before every save
    store.save(wb, master, tmp_path / "b")
    wv = openpyxl.load_workbook(master, data_only=True)
    col = weeks.find_by_date(wv[SC["week"]], date(2026, 11, 6))      # week 45
    sc_w, av_w = wv[SC["week"]], wv[AV["week"]]
    assert sc_w.cell(41, col).value == pytest.approx(1 - 0.33 / 168)      # ES1 DATA
    assert sc_w.cell(37, col).value == pytest.approx(1.0)
    assert sc_w.cell(33, col).value == pytest.approx((6 + 1 - 0.33 / 168) / 7)
    assert av_w.cell(41, col).value == pytest.approx(1 - 0.11 / 168)
    assert av_w.cell(39, col).value == pytest.approx((6 + 1 - 0.11 / 168) / 7)
    assert wv[SC["month"]].cell(1, col).value == 144
    assert wv[SC["year"]].cell(41, col).value == pytest.approx(1 - 2.33 / 7440)
    assert sc_w.cell(2, col).value == 45
    for name in PERIOD_SHEETS:                                             # nothing left blank
        ws = wv[name]
        assert all(ws.cell(r, col).value is not None for r in (1, 2, 37 if name in SC.values() else 33)), name


def test_fresh_master_already_carries_values(master):
    wv = openpyxl.load_workbook(master, data_only=True)
    assert wv[SC["week"]]["B37"].value == pytest.approx(1.0)
    assert wv[SC["month"]]["C1"].value == 120 + 168


def test_fill_to_today_zero_fills_past_weeks_only(wb):
    from sla import fill
    ws = wb[SC["week"]]
    past = weeks.find_by_date(ws, date(2026, 12, 18))
    future = weeks.find_by_date(ws, date(2026, 12, 25))
    assert ws.cell(5, past).value is None
    fill.fill_to_today(wb, date(2026, 12, 19))
    assert ws.cell(5, past).value == 0
    assert wb[AV["week"]].cell(20, past).value == 0
    assert wb[AV["week"]].cell(12, past).value == 0
    assert wb[SC["month"]].cell(5, past).value is not None
    assert ws.cell(5, future).value is None
    assert wb[SC["month"]].cell(5, future).value is None


def test_future_weeks_show_blank_availability(master, tmp_path):
    wb = store.load(master)
    from openpyxl.utils import get_column_letter as L
    ws = wb[SC["week"]]
    future = weeks.find_by_date(ws, date(2027, 6, 4))
    c = L(future)
    assert ws.cell(37, future).value == f'=IF({c}5="","",1-({c}5/{c}1))'
    assert ws.cell(33, future).value.startswith("=IFERROR(AVERAGE(")
    store.save(wb, master, tmp_path / "b")
    wv = openpyxl.load_workbook(master, data_only=True)
    assert wv[SC["week"]].cell(37, future).value is None
    assert wv[SC["week"]].cell(33, future).value is None
    assert wv[SC["week"]]["B37"].value == pytest.approx(1.0)
