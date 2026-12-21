from datetime import date

from sla import apply, comments, weeks
from sla.config import AV, DOWNTIME_SHEET, SC
from sla.downtime import Incident, add_incident


def _inc(d, duration, impact="ES1", services="Data"):
    return Incident(date=d, title="t", impact=impact, services=services, ticket="GNOC-1",
                    priority="P2", duration=duration, culpable="SMTC")


def test_week_cell_comment_single_incident(wb):
    apply.rebuild_from_log(wb, date(2026, 12, 19))
    comments.apply_comments(wb)
    ws = wb[SC["week"]]
    col = weeks.find_by_date(ws, date(2026, 11, 6))          # ES1 DATA incident of 11/3 (0.25h)
    c = ws.cell(9, col).comment
    assert c is not None
    assert c.text == "3rd Nov 0.25 Hours downtime"          # single entry: no "Contributed to total"
    assert c.author == "SLA Report"


def test_week_cell_comment_joins_several_incidents(wb):
    ws_dt = wb[DOWNTIME_SHEET]
    add_incident(ws_dt, _inc(date(2026, 12, 2), 0.25, impact="ES2"))
    add_incident(ws_dt, _inc(date(2026, 12, 4), 0.0833, impact="ES2"))
    apply.rebuild_from_log(wb, date(2026, 12, 19))
    comments.apply_comments(wb)
    ws = wb[SC["week"]]
    col = weeks.find_by_date(ws, date(2026, 12, 4))
    c = ws.cell(13, col).comment.text
    assert c == ("2nd Dec 0.25 Hours downtime & 4th Dec 0.0833 Hours "
                 "Contributed to total 0.3333 Hours")


def test_month_cell_comment_covers_the_whole_month_to_date(wb):
    apply.rebuild_from_log(wb, date(2026, 12, 19))
    comments.apply_comments(wb)
    ws = wb[SC["month"]]
    col = weeks.find_by_date(ws, date(2026, 11, 6))
    c = ws.cell(9, col).comment.text
    assert c == "3rd Nov 2026 0.25 Hours downtime"           # year on cumulative sheets


def test_cell_with_no_matching_incident_says_so(wb):
    comments.apply_comments(wb)
    ws = wb[SC["week"]]
    col = weeks.find_by_date(ws, date(2026, 11, 6))
    ws.cell(13, col).value = 1.5                                 # typed directly, no incident
    comments.apply_comments(wb)
    assert ws.cell(13, col).comment.text == "1.5 Hours entered directly (no matching incident logged)"


def test_zero_cells_get_no_comment(wb):
    comments.apply_comments(wb)
    ws = wb[SC["week"]]
    col = weeks.find_by_date(ws, date(2026, 1, 9))
    assert ws.cell(9, col).comment is None


def test_av_direct_row_comment(wb):
    apply.rebuild_from_log(wb, date(2026, 12, 19))
    comments.apply_comments(wb)
    ws = wb[AV["week"]]
    col = weeks.find_by_date(ws, date(2026, 2, 13))
    c = ws.cell(19, col).comment
    assert c is not None
    assert "2.8 Hours" in c.text


def test_av_group_row_comment_always_shows_the_average(wb):
    """Essentials1 (row 12) is the average of SC ES1 Data/SMS/Voice - even one incident doesn't
    account for the group's value by itself, so the average is always shown."""
    apply.rebuild_from_log(wb, date(2026, 12, 19))
    comments.apply_comments(wb)
    ws = wb[AV["week"]]
    col = weeks.find_by_date(ws, date(2026, 11, 6))
    c = ws.cell(12, col).comment
    assert c is not None
    assert "ESSENTIALS1 DATA" in c.text and "ESSENTIALS1 VOICE" in c.text
    assert c.text.endswith("Average downtime 0.1111 Hours")  # (0.25 + 0 + 0.0833) / 3


def test_av_group_row_comment_on_month_rev_sheet(wb):
    apply.rebuild_from_log(wb, date(2026, 12, 19))
    comments.apply_comments(wb)
    ws = wb[AV["month"]]
    col = weeks.find_by_date(ws, date(2026, 11, 6))
    assert ws.cell(12, col).comment is not None


def test_av_group_row_with_no_incidents_says_so(wb):
    comments.apply_comments(wb)
    ws = wb[AV["week"]]
    col = weeks.find_by_date(ws, date(2026, 1, 9))
    ws.cell(11, col).value = 0.5
    comments.apply_comments(wb)
    assert ws.cell(11, col).comment.text == ("0.5 Hours (average of the Smart Connectivity group; "
                                              "no matching incident logged)")
