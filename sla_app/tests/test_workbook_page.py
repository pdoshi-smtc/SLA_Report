import io
from datetime import date

import openpyxl
import pytest

from sla import config, store, weeks
from sla.config import SC

TODAY = date(2026, 12, 19)


@pytest.fixture
def client(master, tmp_path):
    from app import create_app

    app = create_app(master=master, source=master, backups=tmp_path / "backups", today=lambda: TODAY)
    app.config["TESTING"] = True
    return app.test_client()


def _bytes(wb) -> bytes:
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def _upload(client, data: bytes, name="edited.xlsx"):
    return client.post("/workbook/upload", data={"file": (io.BytesIO(data), name)},
                       content_type="multipart/form-data", follow_redirects=True)


def test_upload_replaces_master(client, master):
    wb = store.load(master)
    ws = wb[SC["week"]]
    col = weeks.find_by_date(ws, date(2026, 11, 13))
    ws.cell(9, col).value = 1.5                                   # edited in Excel
    r = _upload(client, _bytes(wb))
    assert "Workbook uploaded" in r.get_data(as_text=True)
    after = store.load(master)
    assert after[SC["week"]].cell(9, col).value == 1.5
    assert after[SC["month"]].cell(9, col).value is not None          # totals rebuilt
    assert openpyxl.load_workbook(master, data_only=True)[SC["week"]].cell(41, col).value \
        == pytest.approx(1 - 1.5 / 168)                                  # values cached


def test_upload_rejects_workbook_missing_sheets(client, master):
    before = master.read_bytes()
    bad = openpyxl.Workbook()
    bad.active.title = "Something else"
    r = _upload(client, _bytes(bad))
    assert "missing sheet" in r.get_data(as_text=True).lower()
    assert master.read_bytes() == before


def test_upload_rejects_non_excel(client, master):
    before = master.read_bytes()
    r = _upload(client, b"not a workbook", name="notes.txt")
    assert "Upload an Excel file" in r.get_data(as_text=True)
    assert master.read_bytes() == before


def test_upload_original_xlsm_is_prepared(client, master):
    r = _upload(client, config.SOURCE_XLSM.read_bytes(), name="2026 SLA Report.xlsm")
    assert "Workbook uploaded" in r.get_data(as_text=True)
    wb = store.load(master)
    assert wb["2. Month SC SA"]["X55"].value == '=IF(X23="","",1-(X23/X1))'
    assert weeks.week_columns(wb[SC["week"]])[-1].end == date(2028, 2, 25)
