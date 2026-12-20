from datetime import date

import pytest

from sla import store
from sla.config import DOWNTIME_SHEET, SC

TODAY = date(2026, 12, 19)


@pytest.fixture
def client(master, tmp_path):
    from app import create_app

    app = create_app(master=master, source=master, backups=tmp_path / "backups", today=lambda: TODAY)
    app.config["TESTING"] = True
    return app.test_client()


def test_week_get_resolves_and_prefills(client):
    r = client.get("/week?mode=week&week=45&year=2026")
    html = r.get_data(as_text=True)
    assert r.status_code == 200
    assert "11-06-2026" in html
    assert 'name="sc_9"' in html and 'value="0.33"' in html


def test_week_inputs_are_labelled_in_hours(client):
    html = client.get("/week?mode=week&week=45&year=2026").get_data(as_text=True)
    assert "AirVantage &amp; Other – downtime (hours)" in html
    assert "Smart Connectivity (SC SA) – downtime (hours)" in html
    assert html.count('class="unit">h</span>') == 17 + 10


def test_week_post_saves_and_updates_rolling(client, master):
    r = client.post("/week", data={"end": "2026-12-11", "sc_5": "2"}, follow_redirects=True)
    assert r.status_code == 200
    assert "Saved" in r.get_data(as_text=True)
    wb = store.load(master)
    assert wb[SC["week"]].cell(5, 55).value == 2.0
    assert wb[SC["rolling"]].cell(5, 55).value >= 2.0


def test_week_post_rejects_bad_hours(client, master):
    before = master.read_bytes()
    r = client.post("/week", data={"end": "2026-12-11", "sc_5": "abc"}, follow_redirects=True)
    assert "enter a number" in r.get_data(as_text=True)
    assert master.read_bytes() == before


def test_downtime_add_and_list(client):
    r = client.post("/downtime", data={
        "date": "2026-12-15", "title": "Test outage on ES3", "impact": ["ES3"], "services": ["Data"],
        "ticket": "GNOC-99999", "priority": "P2", "duration": "0.5", "culpable": "SMTC",
    }, follow_redirects=True)
    assert r.status_code == 200
    assert "Test outage on ES3" in client.get("/downtime").get_data(as_text=True)


def test_editing_2025_incident_hides_services(client):
    html = client.get("/downtime?edit=2").get_data(as_text=True)          # 2025 table, no Services column
    assert 'name="services"' not in html
    assert "The 2025 table has no Services column" in html
    assert 'name="services"' in client.get("/downtime?edit=17").get_data(as_text=True)  # 2026 table


def test_output_post_writes_sheet(client, master):
    r = client.post("/output", data={"mode": "date", "date": "11-06-2026", "notes_av": "", "notes_sc": ""})
    assert r.status_code == 200
    assert "99.9345%" in r.get_data(as_text=True)
    assert store.load(master).worksheets[0].title == "SLA Output"


def test_output_for_week_ending_after_today_includes_rolling(client, master):
    client.post("/week", data={"end": "2026-12-25", "sc_9": "2"}, follow_redirects=True)
    client.post("/output", data={"mode": "date", "date": "12-25-2026"})
    ws = store.load(master).worksheets[0]
    assert ws["J11"].value == pytest.approx(1 - 2 / 168)            # ES1 DATA week
    assert ws["N11"].value < 1                                       # rolling must include it too


def test_download_returns_xlsx(client):
    r = client.get("/download")
    assert r.status_code == 200
    assert ".xlsx" in r.headers["Content-Disposition"]


def test_locked_master_flashes_message(client, monkeypatch):
    def locked(*a, **k):
        raise store.MasterLockedError("Close the workbook in Excel and try again.")

    monkeypatch.setattr(store, "save", locked)
    r = client.post("/week", data={"end": "2026-12-11", "sc_5": "1"}, follow_redirects=True)
    assert "Close the workbook in Excel" in r.get_data(as_text=True)


def test_week_beyond_last_column_is_added(client, master):
    r = client.get("/week?mode=week&week=9&year=2028")
    assert "03-03-2028" in r.get_data(as_text=True)
    client.post("/week", data={"end": "2028-03-03", "sc_5": "1"}, follow_redirects=True)
    from sla import weeks
    assert weeks.week_columns(store.load(master)[SC["week"]])[-1].end == date(2028, 3, 3)


def test_startup_fills_weeks_up_to_today_only(client, master):
    from sla import weeks
    ws = store.load(master)[SC["week"]]
    assert ws.cell(5, weeks.find_by_date(ws, date(2026, 12, 18))).value == 0
    assert ws.cell(5, weeks.find_by_date(ws, date(2026, 12, 25))).value is None


def test_week_date_is_picked_from_calendar(client):
    html = client.get("/week?mode=date&date=2026-11-04").get_data(as_text=True)
    assert 'type="date" name="date"' in html
    assert 'value="2026-11-04"' in html                 # picker keeps the chosen day
    assert "11-06-2026" in html                         # resolved to week 45
    assert "Week 45" in html
    html = client.get("/week?mode=date&date=11-04-2026").get_data(as_text=True)   # old format still works
    assert 'value="2026-11-04"' in html and "Week 45" in html


def test_week_page_opens_latest_finished_week_with_saved_data(client):
    html = client.get("/week").get_data(as_text=True)
    assert "Week 51" in html and "12-18-2026" in html                  # latest week ending <= today
    assert 'name="sc_5"' in html
    assert "already saved in the workbook" in html
    assert "same for all" not in html and "same-all" not in html


def test_week_picker_loads_on_change(client):
    html = client.get("/week").get_data(as_text=True)
    assert 'data-autosubmit' in html
