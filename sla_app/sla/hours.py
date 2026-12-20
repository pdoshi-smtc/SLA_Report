"""Evaluate the simple header formulas the workbook uses (number or =<COL><row>+<n>)."""
import re

from openpyxl.utils import column_index_from_string

_CHAIN = re.compile(r"^=\s*\$?([A-Z]{1,3})\$?(\d+)\s*\+\s*([0-9.]+)\s*$")


def cell_number(ws, row: int, col: int) -> float:
    seen = 0
    total = 0.0
    while True:
        v = ws.cell(row, col).value
        if isinstance(v, (int, float)) and not isinstance(v, bool):
            return total + v
        if isinstance(v, str):
            m = _CHAIN.match(v.strip())
            if m and int(m.group(2)) == row:
                total += float(m.group(3))
                col = column_index_from_string(m.group(1))
                seen += 1
                if seen > 1000:
                    break
                continue
        break
    raise ValueError(f"{ws.title}!{ws.cell(row, col).coordinate}: cannot evaluate {v!r}")


def column_hours(ws, col: int) -> float:
    return cell_number(ws, 1, col)
