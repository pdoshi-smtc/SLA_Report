"""Store calculated results next to the formulas in a saved workbook.

openpyxl writes formulas with an empty cached value, so Excel's Protected View, previews and
other viewers show blank cells until a recalculation. We compute the same numbers in Python
(HOURS, Week #, every SERVICE AVAILABILITY % cell) and write them into the file's XML.
"""
import html
import re
import shutil
import zipfile
from pathlib import Path

from openpyxl.utils import get_column_letter

from . import config
from .hours import cell_number, column_hours
from .weeks import week_columns

SC_OVERALL = {33: [37, 41, 45, 49, 53, 55, 59], 34: [38, 42, 46, 50, 56], 35: [39, 43, 47, 51, 57]}
AV_OVERALL = {39: list(range(40, 47))}


def availability_formula(letter: str, downtime_row: int) -> str:
    """1 - downtime / hours, blank while the week's downtime is blank (future weeks)."""
    d = f"{letter}{downtime_row}"
    return f'=IF({d}="","",1-({d}/{letter}1))'


def is_availability_formula(v) -> bool:
    return isinstance(v, str) and (v.startswith("=1-(") or v.startswith("=IF(") and "1-(" in v)


def overall_formula(rows: list[int], letter: str) -> str:
    if rows == list(range(rows[0], rows[-1] + 1)):
        refs = f"{letter}{rows[0]}:{letter}{rows[-1]}"
    else:
        refs = ",".join(f"{letter}{r}" for r in rows)
    return f'=IFERROR(AVERAGE({refs}),"")'


def _num(v) -> float:
    return float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else 0.0


def _is_formula(v) -> bool:
    return isinstance(v, str) and v.startswith("=")


def compute_values(wb) -> dict[str, dict[str, float]]:
    """{sheet title: {cell ref: value}} for every formula cell we know how to calculate."""
    out = {}
    for sheets, avail_rows, offset, overall in ((config.SC, config.SC_AVAIL_ROWS, 32, SC_OVERALL),
                                                (config.AV, config.AV_AVAIL_ROWS, 29, AV_OVERALL)):
        for name in sheets.values():
            ws = wb[name]
            vals = {}
            for wc in week_columns(ws):
                col, L = wc.col, get_column_letter(wc.col)
                hours = column_hours(ws, col)
                if _is_formula(ws.cell(1, col).value):
                    vals[f"{L}1"] = hours
                if _is_formula(ws.cell(2, col).value):
                    vals[f"{L}2"] = cell_number(ws, 2, col)
                avail = {}
                for r in avail_rows:
                    downtime = ws.cell(r - offset, col).value
                    if is_availability_formula(ws.cell(r, col).value) and downtime not in (None, ""):
                        avail[r] = 1 - _num(downtime) / hours
                        vals[f"{L}{r}"] = avail[r]
                for r, src in overall.items():
                    if _is_formula(ws.cell(r, col).value) and all(s in avail for s in src):
                        vals[f"{L}{r}"] = sum(avail[s] for s in src) / len(src)
            out[ws.title] = vals
    return out


_CELL = re.compile(r'<c r="([A-Z]+[0-9]+)"([^>]*)><f>(.*?)</f><v\s*/?>(?:</v>)?</c>', re.S)


def _sheet_parts(z: zipfile.ZipFile) -> dict[str, str]:
    wbxml = z.read("xl/workbook.xml").decode("utf-8")
    rels = z.read("xl/_rels/workbook.xml.rels").decode("utf-8")
    targets = {m.group(1): m.group(2) for m in re.finditer(r'<Relationship[^>]*Id="([^"]+)"[^>]*Target="([^"]+)"', rels)}
    targets.update({m.group(2): m.group(1) for m in re.finditer(r'<Relationship[^>]*Target="([^"]+)"[^>]*Id="([^"]+)"', rels)})
    parts = {}
    for m in re.finditer(r'<sheet [^>]*?name="([^"]+)"[^>]*?r:id="([^"]+)"', wbxml):
        target = targets[m.group(2)].lstrip("/")
        parts[html.unescape(m.group(1))] = target if target.startswith("xl/") else f"xl/{target}"
    return parts


def inject(path: Path, values: dict[str, dict[str, float]]) -> None:
    """Rewrite the .xlsx at `path`, filling the cached value of the listed formula cells."""
    tmp = Path(str(path) + ".cache")
    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        parts = {p: values[name] for name, p in _sheet_parts(zin).items() if name in values}
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename in parts:
                vals = parts[item.filename]

                def fill(m, vals=vals):
                    v = vals.get(m.group(1))
                    if v is None:
                        return m.group(0)
                    return f'<c r="{m.group(1)}"{m.group(2)}><f>{m.group(3)}</f><v>{repr(float(v))}</v></c>'

                data = _CELL.sub(fill, data.decode("utf-8")).encode("utf-8")
            zout.writestr(item, data)
    shutil.move(tmp, path)
