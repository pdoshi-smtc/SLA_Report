from datetime import date

from sla import downtime
from sla.config import DOWNTIME_SHEET, SC_ROWS
from sla.downtime import Incident


def _inc(impact, duration, services="", d=date(2026, 3, 3)):
    return Incident(date=d, title="t", impact=impact, services=services, ticket="GNOC-1",
                    priority="P2", duration=duration, culpable="SMTC")


def test_read_incidents_both_tables(wb):
    incs = downtime.read_incidents(wb[DOWNTIME_SHEET])
    assert len(incs) == 12
    assert incs[0].date == date(2025, 3, 19)
    assert "DEVICE MANAGEMENT" in downtime.clean_text(incs[0].impact)
    assert incs[0].duration == 9.38
    es1 = [i for i in incs if i.date == date(2026, 11, 3)][0]
    assert downtime.clean_text(es1.services) == "DATA"
    assert all(i.title != "Average" for i in incs)


def test_sc_hits_all_sc():
    hits = downtime.sc_hits(_inc("ALL SC", 3.45))
    assert hits == {r: 3.45 for r in SC_ROWS}


def test_sc_hits_services_filter():
    assert downtime.sc_hits(_inc("ES1", 0.0833, "Voice")) == {11: 0.0833}


def test_av_hits_groups_and_premium_date():
    before = downtime.av_hits(_inc("ALL SC", 3.0), date(2026, 7, 31))
    assert before == {r: 3.0 for r in (11, 12, 13, 14, 15, 16)}
    after = downtime.av_hits(_inc("ALL SC", 3.0), date(2026, 8, 7))
    assert after[17] == 3.0
    assert downtime.av_hits(_inc("ES1", 0.3, "Data"), date(2026, 8, 7)) == {12: 0.3 / 3}


def test_av_hits_platform_names():
    assert downtime.av_hits(_inc("Device management & ALMS", 9.38), date(2025, 12, 5)) == {6: 9.38, 22: 9.38}
    assert downtime.av_hits(_inc("AMM", 3.05), date(2025, 12, 5)) == {23: 3.05}


def test_add_update_delete_roundtrip(wb):
    ws = wb[DOWNTIME_SHEET]
    row = downtime.add_incident(ws, _inc("ES2", 1.0, "Data, SMS"))
    incs = downtime.read_incidents(ws)
    assert len(incs) == 13 and incs[-1].row == row and incs[-1].impact == "ES2"
    downtime.update_incident(ws, row, _inc("ES2", 1.5, "Data"))
    assert [i for i in downtime.read_incidents(ws) if i.row == row][0].duration == 1.5
    downtime.delete_incident(ws, row)
    assert len(downtime.read_incidents(ws)) == 12


def test_remove_incidents_before_drops_whole_2025_table(wb):
    from sla.config import DOWNTIME_SHEET
    ws = wb[DOWNTIME_SHEET]
    before = len(downtime.read_incidents(ws))
    removed = downtime.remove_incidents_before(ws, date(2026, 1, 1))
    after = downtime.read_incidents(ws)
    assert removed == before - len(after)
    assert all(i.date >= date(2026, 1, 1) for i in after)
    headers = [r for r in range(1, ws.max_row + 1) if downtime.clean_text(ws.cell(r, 2).value) == "DATE"]
    assert len(headers) == 1                                # the 2025 table's header is gone too
    assert "2026" in str(ws.cell(headers[0], 3).value)
