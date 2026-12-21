"""Master workbook: one-time creation from the .xlsm, load, and safe save with backups."""
import os
import shutil
import time
from datetime import datetime
from pathlib import Path

import openpyxl
from openpyxl.formatting.formatting import ConditionalFormattingList
from openpyxl.utils import get_column_letter

from . import cache, config, downtime


class MasterLockedError(Exception):
    pass


REPLACE_ATTEMPTS = 10
REPLACE_WAIT_S = 0.3



REQUIRED_SHEETS = [*config.PERIOD_SHEETS, config.DOWNTIME_SHEET]


def missing_sheets(wb) -> list[str]:
    return [name for name in REQUIRED_SHEETS if name not in wb.sheetnames]


def init_master(source: Path, dest: Path) -> None:
    """Create the master .xlsx from the original .xlsm, once. Never touches the source."""
    if dest.exists():
        return
    wb = openpyxl.load_workbook(source, keep_vba=False)
    prepare_workbook(wb)
    dest.parent.mkdir(parents=True, exist_ok=True)
    wb.calculation.fullCalcOnLoad = True
    wb.save(dest)
    cache.inject(dest, cache.compute_values(wb))


def prepare_workbook(wb) -> None:
    """Bring any copy of the report workbook to the app's layout. Safe to run again on a
    workbook that was already prepared (e.g. one downloaded from the app and edited)."""
    # Every availability cell is "1 - downtime / hours" of its own column. Rewriting them all to
    # that form repairs the source's broken ones (Premium row 46 on Month/Year AV divided by the
    # week #; Month SC X55 pointed at the previous column's date).
    from .extend import ensure_first_week
    added_before = ensure_first_week(wb, config.FIRST_WEEK)   # weeks back to the oldest incident
    if added_before:      # the new (empty) weeks get the hours of the incidents logged in them
        from . import apply
        for inc in downtime.read_incidents(wb[config.DOWNTIME_SHEET]):
            if config.COVERAGE_START <= inc.date and apply.week_end_for(inc.date) < added_before:
                apply.apply_incident(wb, inc, +1)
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
    from .extend import restyle_added_columns
    restyle_added_columns(wb)
    # Sheet order: SLA Output, Downtime Entries, SC Week..Rolling, AV Week..Rolling, then the rest.
    order = [config.OUTPUT_SHEET, config.DOWNTIME_SHEET, *config.SC.values(), *config.AV.values()]
    first = [wb[n] for n in order if n in wb.sheetnames]
    wb._sheets = first + [ws for ws in wb._sheets if ws not in first]
    wb.active = 0
    downtime.tidy_impacts(wb[config.DOWNTIME_SHEET])   # no bullets in Service Impact
    # Sheet colour rules: the yellow "between 0.9989 and 0.9993" rule left 99.93%-99.94% uncoloured.
    for name in config.PERIOD_SHEETS:
        for cf in wb[name].conditional_formatting:
            for rule in cf.rules:
                if rule.type == "cellIs" and rule.operator == "between" and list(rule.formula) == ["0.9989", "0.9993"]:
                    rule.formula = ["0.9989", "0.99939999"]
    # The original workbook rounded any availability over 99.99% to a plain "100%" display (a
    # conditional-format rule overriding the cell's own 0.0000% format with "0%"). Drop that
    # override so every availability cell always shows its full 4 decimal places.
    for name in config.PERIOD_SHEETS:
        ws = wb[name]
        rebuilt = ConditionalFormattingList()
        for cf in ws.conditional_formatting:
            for rule in cf.rules:
                if not (rule.type == "cellIs" and rule.operator == "greaterThan"
                        and list(rule.formula or []) == ["0.9999"]
                        and rule.dxf and rule.dxf.numFmt and rule.dxf.numFmt.formatCode == "0%"):
                    rebuilt.add(str(cf.sqref), rule)
        ws.conditional_formatting = rebuilt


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

