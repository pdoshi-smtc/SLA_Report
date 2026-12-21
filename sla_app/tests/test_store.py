import os
import zipfile

import pytest

from sla import config, store
from sla.config import AV, SC


def test_init_master_creates_xlsx_without_vba(master):
    assert master.exists()
    store.load(master)
    with zipfile.ZipFile(master) as z:
        assert "xl/vbaProject.bin" not in z.namelist()


def test_init_master_fixes_premium_formula(wb):
    assert wb["2. Month AV and Other SA (REV)"]["B46"].value == '=IF(B17="","",1-(B17/B1))'
    assert wb["3. Year AV and Other SA"]["C46"].value == '=IF(C17="","",1-(C17/C1))'


def test_init_master_normalises_every_availability_formula(wb):
    from openpyxl.utils import get_column_letter
    assert wb["2. Month SC SA"]["X55"].value == '=IF(X23="","",1-(X23/X1))'   # was =1-(W27/W3)
    bad = []
    for sheets, offset, rows in ((SC, 32, config.SC_AVAIL_ROWS), (AV, 29, config.AV_AVAIL_ROWS)):
        for name in sheets.values():
            ws = wb[name]
            for col in range(2, ws.max_column + 1):
                L = get_column_letter(col)
                for r in rows:
                    v = ws.cell(r, col).value
                    want = f'=IF({L}{r - offset}="","",1-({L}{r - offset}/{L}1))'
                    if isinstance(v, str) and "1-(" in v and v != want:
                        bad.append(f"{name}!{L}{r}={v}")
    assert bad == []


def test_init_master_extends_to_last_week_of_feb_2028(wb):
    from datetime import date
    from sla import weeks
    for name in config.PERIOD_SHEETS:
        assert weeks.week_columns(wb[name])[-1].end == date(2028, 2, 25), name


def test_init_master_sets_4dp_formats(wb):
    assert wb[SC["month"]]["B5"].number_format == "0.0000"
    assert wb[SC["week"]]["B37"].number_format == "0.0000%"
    assert wb[AV["rolling"]]["B33"].number_format == "0.0000%"


def test_init_master_keeps_existing(master):
    before = master.stat().st_mtime_ns
    store.init_master(config.SOURCE_XLSM, master)
    assert master.stat().st_mtime_ns == before


def test_save_writes_backup_and_prunes(master, tmp_path):
    backups = tmp_path / "backups"
    wb = store.load(master)
    for _ in range(22):
        store.save(wb, master, backups, keep=20)
    assert len(list(backups.iterdir())) == 20
    store.load(master)


def test_save_retries_transient_lock(master, tmp_path, monkeypatch):
    real_replace = os.replace
    calls = {"n": 0}

    def flaky(src, dst):
        calls["n"] += 1
        if calls["n"] <= 2:
            raise PermissionError("briefly locked by a scanner")
        real_replace(src, dst)

    monkeypatch.setattr(os, "replace", flaky)
    wb = store.load(master)
    wb.worksheets[0]["Z1"] = "after-retry"
    store.save(wb, master, tmp_path / "backups")
    assert store.load(master).worksheets[0]["Z1"].value == "after-retry"


def test_save_locked_raises_friendly(master, tmp_path, monkeypatch):
    original = master.read_bytes()
    wb = store.load(master)

    def locked(*a, **k):
        raise PermissionError("locked")

    monkeypatch.setattr(os, "replace", locked)
    with pytest.raises(store.MasterLockedError, match="Close the workbook in Excel"):
        store.save(wb, master, tmp_path / "backups")
    assert master.read_bytes() == original
    assert not list(tmp_path.glob("*.tmp.xlsx"))


def test_prepare_removes_round_to_100_percent_display_rule(wb):
    """The original workbook rounded any availability above 99.99% to a plain "100%" display
    via a conditional-format override. The app shows full precision instead."""
    from sla.config import PERIOD_SHEETS
    for name in PERIOD_SHEETS:
        for cf in wb[name].conditional_formatting:
            for rule in cf.rules:
                is_the_rule = (rule.type == "cellIs" and rule.operator == "greaterThan"
                               and list(rule.formula or []) == ["0.9999"]
                               and rule.dxf and rule.dxf.numFmt and rule.dxf.numFmt.formatCode == "0%")
                assert not is_the_rule, f"{name} still rounds >99.99% to 100%"
