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


def _cf_ranges(ws):
    return [str(cf.sqref) for cf in ws.conditional_formatting]


def test_added_columns_keep_the_sheet_formatting(wb):
    """Columns added after BN (02-26-2027) look exactly like BN: same cell styles and the same
    conditional-formatting colours (yellow empty inputs, green/amber/red availability)."""
    from openpyxl.styles.cell_style import StyleArray
    from openpyxl.utils import get_column_letter as L
    for name in (SC["week"], SC["rolling"], "1. Week AV and Other SA", "4. Rolling 12 Mos AV and Other "):
        ws = wb[name]
        last = weeks.week_columns(ws)[-1].col                       # 2028-02-25, added by the app
        for r in range(1, 60):
            got, want = ws.cell(r, last)._style, ws.cell(r, 65)._style   # BM: an ordinary column
            assert (got or StyleArray()) == (want or StyleArray()), f"{name}!{L(last)}{r}"
    for name in PERIOD_SHEETS:
        ws = wb[name]
        last = weeks.week_columns(ws)[-1].col
        cells = [(r, c) for cf in ws.conditional_formatting for rng in cf.sqref.ranges
                 for r in (rng.min_row, rng.max_row) for c in (rng.max_col,)]
        assert any(c == last for _, c in cells), name                    # rules reach the last column
        assert not any(c == 66 for _, c in cells), name                  # none still stop at BN
    ws = wb[SC["week"]]
    last = weeks.week_columns(ws)[-1].col
    for row in (5, 21, 27, 37, 59):
        assert any(rng.min_row <= row <= rng.max_row and rng.max_col == last
                   for cf in ws.conditional_formatting for rng in cf.sqref.ranges), row


def test_prepare_repairs_formatting_of_columns_added_earlier(wb):
    """A master built before the fix (or an uploaded file) gets its added columns re-styled."""
    from openpyxl.formatting.formatting import ConditionalFormattingList
    from openpyxl.styles import PatternFill
    from openpyxl.styles.cell_style import StyleArray
    from sla import store
    ws = wb[SC["week"]]
    last = weeks.week_columns(ws)[-1].col
    ws.cell(29, last).fill = PatternFill("solid", fgColor="FF000000")      # the black row
    shrunk = ConditionalFormattingList()                                   # rules stop at BN again
    for cf in ws.conditional_formatting:
        parts = " ".join(f"{r.coord.split(':')[0]}:{'BN' if r.max_col == last else r.coord.split(':')[1].rstrip('0123456789')}{r.max_row}"
                         for r in cf.sqref.ranges)
        for rule in cf.rules:
            shrunk.add(parts, rule)
    ws.conditional_formatting = shrunk
    store.prepare_workbook(wb)
    assert (ws.cell(29, last)._style or StyleArray()) == (ws.cell(29, 65)._style or StyleArray())
    assert any(rng.max_col == last for cf in ws.conditional_formatting for rng in cf.sqref.ranges)


def _dims_covering(ws, col):
    return [d for d in ws.column_dimensions.values() if d.min and d.max and d.min <= col <= d.max]


def test_column_definitions_do_not_overlap_or_leave_black(wb):
    from openpyxl.styles.cell_style import StyleArray
    for name in PERIOD_SHEETS:
        ws = wb[name]
        spans = sorted((d.min, d.max) for d in ws.column_dimensions.values() if d.min and d.max)
        for (a1, b1), (a2, b2) in zip(spans, spans[1:]):
            assert b1 < a2, f"{name}: overlapping <col> {a1}-{b1} and {a2}-{b2}"
        bn = _dims_covering(ws, 66)
        bo = _dims_covering(ws, 67)
        assert len(bo) == len(bn) <= 1, name                            # no leftover entry on BO
        if bn:
            assert (bo[0]._style or StyleArray()) == (bn[0]._style or StyleArray()), name


def test_no_thick_end_bars_in_header_rows(wb):
    for name in PERIOD_SHEETS:
        ws = wb[name]
        last = weeks.week_columns(ws)[-1].col
        for col in range(66, last):
            for row in (1, 2, 3):
                assert ws.cell(row, col).border.right.style != "thick", f"{name} row {row} col {col}"


def _marked(ws, end):
    col = weeks.find_by_date(ws, end)
    return (ws.cell(5, col).border.left.style == "mediumDashed"
            and ws.cell(1, col).fill.fgColor.rgb == "FFFF0000")


def test_new_period_columns_get_dashed_line_and_red_hours(wb):
    m, q, y = wb[SC["month"]], wb[SC["qtr"]], wb[SC["year"]]
    assert _marked(m, date(2027, 3, 5)) and not _marked(m, date(2027, 3, 12))
    assert _marked(m, date(2028, 2, 4))
    assert _marked(q, date(2027, 4, 2)) and not _marked(q, date(2027, 5, 7))
    assert _marked(y, date(2027, 1, 1)) and _marked(y, date(2028, 1, 7))
    assert not _marked(y, date(2027, 3, 5))
    assert _marked(wb["2. Month AV and Other SA (REV)"], date(2027, 3, 5))
