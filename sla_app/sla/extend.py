"""Append week columns to all 10 period sheets when a week beyond the last column is needed."""
from copy import copy
from datetime import date, timedelta

from openpyxl.formula.translate import Translator
from openpyxl.utils import get_column_letter

from . import config
from .weeks import week_columns

_PERIOD_OF = {}
for _k, _n in config.SC.items():
    _PERIOD_OF[_n] = _k
for _k, _n in config.AV.items():
    _PERIOD_OF[_n] = _k


def _period_start(d: date, period: str) -> date:
    if period == "month":
        return date(d.year, d.month, 1)
    if period == "qtr":
        return date(d.year, 3 * ((d.month - 1) // 3) + 1, 1)
    return date(d.year, 1, 1)


def _add_column(ws, period: str) -> date:
    last = week_columns(ws)[-1]
    prev, col = last.col, last.col + 1
    pl, nl = get_column_letter(prev), get_column_letter(col)
    end = last.end + timedelta(days=7)

    for row in range(1, ws.max_row + 1):
        src, dst = ws.cell(row, prev), ws.cell(row, col)
        if src.has_style:
            dst._style = copy(src._style)
        if row == 1:
            if period == "week":
                dst.value = 168
            elif period == "rolling":
                dst.value = 8760
            elif _period_start(end, period) != _period_start(last.end, period):
                dst.value = ((end - _period_start(end, period)).days + 1) * 24
            else:
                dst.value = f"={pl}1+168"
        elif row == 2:
            dst.value = 1 if end.year != last.end.year else f"={pl}2+1"
        elif row == 3:
            dst.value = end
        elif isinstance(src.value, str) and src.value.startswith("="):
            dst.value = Translator(src.value, origin=f"{pl}{row}").translate_formula(f"{nl}{row}")
        else:
            dst.value = None
    if ws.column_dimensions[pl].width:
        ws.column_dimensions[nl].width = ws.column_dimensions[pl].width
    return end


def add_next_column(wb) -> date:
    ends = {_add_column(wb[name], _PERIOD_OF[name]) for name in config.PERIOD_SHEETS}
    assert len(ends) == 1, f"sheets out of step: {ends}"
    return ends.pop()
