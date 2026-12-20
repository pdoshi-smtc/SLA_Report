"""Master workbook: one-time creation from the .xlsm, load, and safe save with backups."""
import os
import shutil
import time
from datetime import datetime
from pathlib import Path

import openpyxl
from openpyxl.utils import get_column_letter

from . import cache, config


class MasterLockedError(Exception):
    pass


REPLACE_ATTEMPTS = 10
REPLACE_WAIT_S = 0.3



def init_master(source: Path, dest: Path) -> None:
    """Create the master .xlsx from the original .xlsm, once. Never touches the source."""
    if dest.exists():
        return
    wb = openpyxl.load_workbook(source, keep_vba=False)

    # Every availability cell is "1 - downtime / hours" of its own column. Rewriting them all to
    # that form repairs the source's broken ones (Premium row 46 on Month/Year AV divided by the
    # week #; Month SC X55 pointed at the previous column's date).
    for sheets, rows, avail, offset in ((config.SC, config.SC_ROWS, config.SC_AVAIL_ROWS, 32),
                                        (config.AV, config.AV_ROWS, config.AV_AVAIL_ROWS, 29)):
        for name in sheets.values():
            ws = wb[name]
            for col in range(2, ws.max_column + 1):
                letter = get_column_letter(col)
                for r in rows:
                    ws.cell(r, col).number_format = config.FMT_HOURS
                for r in avail:
                    cell = ws.cell(r, col)
                    cell.number_format = config.FMT_PCT
                    if isinstance(cell.value, str) and cell.value.replace(" ", "").startswith("=1-("):
                        cell.value = cache.availability_formula(letter, r - offset)

    # SC OVERALL (rows 33-35) and Smart Connectivity Overall (AV row 39) are averages of the
    # group rows - the same definition the SLA Output uses.
    from .cache import AV_OVERALL, SC_OVERALL, overall_formula
    from .weeks import ensure_week, week_columns  # local import: weeks -> extend -> config
    for sheets, overall in ((config.SC, SC_OVERALL), (config.AV, AV_OVERALL)):
        for name in sheets.values():
            ws = wb[name]
            for wc in week_columns(ws):
                letter = get_column_letter(wc.col)
                for r, src in overall.items():
                    ws.cell(r, wc.col).value = overall_formula(src, letter)
                    ws.cell(r, wc.col).number_format = config.FMT_PCT
    ensure_week(wb, config.LAST_WEEK)

    dest.parent.mkdir(parents=True, exist_ok=True)
    wb.calculation.fullCalcOnLoad = True
    wb.save(dest)
    cache.inject(dest, cache.compute_values(wb))


def load(path: Path):
    return openpyxl.load_workbook(path)


def save(wb, path: Path, backup_dir: Path, keep: int = 20) -> None:
    """Back up the current master, then write atomically (temp file + replace)."""
    backup_dir.mkdir(parents=True, exist_ok=True)
    if path.exists():
        stamp = datetime.now().strftime("%Y%m%d-%H%M%S-%f")
        shutil.copy2(path, backup_dir / f"master-{stamp}.xlsx")
        for old in sorted(backup_dir.glob("master-*.xlsx"))[:-keep]:
            old.unlink()

    tmp = path.with_suffix(".tmp.xlsx")
    wb.calculation.fullCalcOnLoad = True
    try:
        wb.save(tmp)
        cache.inject(tmp, cache.compute_values(wb))
        # Windows virus scanners / indexers briefly lock a just-written file: retry before
        # concluding the workbook is open in Excel.
        for attempt in range(REPLACE_ATTEMPTS):
            try:
                os.replace(tmp, path)
                break
            except PermissionError:
                if attempt == REPLACE_ATTEMPTS - 1:
                    raise
                time.sleep(REPLACE_WAIT_S)
    except PermissionError as exc:
        tmp.unlink(missing_ok=True)
        raise MasterLockedError("Close the workbook in Excel and try again.") from exc
