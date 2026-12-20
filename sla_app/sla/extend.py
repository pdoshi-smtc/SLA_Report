"""Append week columns to all 10 period sheets when a week beyond the last column is needed."""
from copy import copy
from datetime import date, timedelta

from openpyxl.formatting.formatting import ConditionalFormattingList
from openpyxl.formula.translate import Translator
from openpyxl.styles import Border, PatternFill, Side
from openpyxl.styles.cell_style import StyleArray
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
        # Copy the look exactly - also "no formatting", so leftovers in the file don't show.
        dst._style = copy(src._style) if src._style is not None else StyleArray()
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
    _extend_conditional_formatting(ws, prev, col)
    style_column(ws, col, period, previous_end=last.end)
    return end


def _extend_conditional_formatting(ws, prev: int, col: int) -> None:
    """Stretch every conditional-format range that ends at (or after) `prev` to end at `col`, so
    new columns get the same colours (yellow empty inputs, green/amber/red availability...)."""
    rebuilt = ConditionalFormattingList()
    for cf in ws.conditional_formatting:
        parts = []
        for rng in cf.sqref.ranges:
            max_col = col if rng.max_col >= prev else rng.max_col
            parts.append(f"{get_column_letter(rng.min_col)}{rng.min_row}:{get_column_letter(max_col)}{rng.max_row}")
        for rule in cf.rules:
            rebuilt.add(" ".join(parts), rule)
    ws.conditional_formatting = rebuilt


def _hours_value(period: str, end: date, prev_end, prev_letter: str):
    """Row-1 HOURS of a week column, the way the workbook writes them."""
    if period == "week":
        return 168
    if period == "rolling":
        return 8760
    if prev_end is None or _period_start(end, period) != _period_start(prev_end, period):
        return ((end - _period_start(end, period)).days + 1) * 24
    return f"={prev_letter}1+168"


def _prepend_columns(ws, period: str, n: int) -> None:
    """Insert n week columns before the first one (column B), moving everything right."""
    old_first = week_columns(ws)[0]
    # Formulas move with their cells but openpyxl does not rewrite them: translate by n columns.
    formulas = {}
    for row in ws.iter_rows(min_col=2):
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("="):
                formulas[(c.row, c.column)] = c.value
    ws.insert_cols(2, n)
    for (r, col), f in formulas.items():
        ws.cell(r, col + n).value = Translator(f, origin=f"{get_column_letter(col)}{r}").translate_formula(
            f"{get_column_letter(col + n)}{r}")
    src_col = old_first.col + n                                       # the old first column, moved
    normal, _ = _template_cols(ws)
    style_src = normal or src_col
    first_end = old_first.end - timedelta(days=7 * n)
    for i in range(n + 1):                                            # new columns + old first one
        col, end = 2 + i, first_end + timedelta(days=7 * i)
        prev_end = end - timedelta(days=7) if i else None
        letter, prev_letter = get_column_letter(col), get_column_letter(col - 1)
        ws.cell(1, col).value = _hours_value(period, end, prev_end, prev_letter)
        if i == n:
            ws.cell(2, col).value = 1 if end.year != prev_end.year else f"={prev_letter}2+1"
            break
        first_friday = date(end.year, 1, 1) + timedelta(days=(4 - date(end.year, 1, 1).weekday()) % 7)
        ws.cell(2, col).value = ((end - first_friday).days // 7 + 1) if (i == 0 or end.year != prev_end.year) \
            else f"={prev_letter}2+1"
        ws.cell(3, col).value = end
        for row in range(1, ws.max_row + 1):
            src = ws.cell(row, style_src)
            ws.cell(row, col)._style = copy(src._style) if src._style is not None else StyleArray()
            if row > 3:
                f = ws.cell(row, src_col).value
                ws.cell(row, col).value = (Translator(f, origin=f"{get_column_letter(src_col)}{row}")
                                           .translate_formula(f"{letter}{row}")
                                           if isinstance(f, str) and f.startswith("=") else None)
    # Colour rules: shift right by n and start again at column B.
    rebuilt = ConditionalFormattingList()
    for cf in ws.conditional_formatting:
        parts = []
        for rng in cf.sqref.ranges:
            lo, hi = rng.min_col + n, rng.max_col + n
            if rng.min_col == 2:
                lo = 2
            parts.append(f"{get_column_letter(lo)}{rng.min_row}:{get_column_letter(hi)}{rng.max_row}")
        for rule in cf.rules:
            rebuilt.add(" ".join(parts), rule)
    ws.conditional_formatting = rebuilt
    # Column widths: A as it was; B..template one group, the rest one trailing group.
    dims = ws.column_dimensions
    _, template = _template_cols(ws)
    base = next((d for d in dims.values() if d.min and d.max and d.min <= template - n <= d.max and d.min > 1), None)
    width = base.width if base is not None else 11.57
    style = copy(base._style) if base is not None else None
    for key in [k for k, d in dims.items() if k != "A"]:
        del dims[key]
    if "A" in dims:
        dims["A"].min = dims["A"].max = 1
    for lo, hi, key in ((2, template, "B"), (template + 1, 16384, get_column_letter(template + 1))):
        d = dims[key]
        d.min, d.max, d.width = lo, hi, width
        if style is not None:
            d._style = copy(style)


def _remove_leading_columns(ws, period: str, count: int) -> None:
    """Delete the first `count` week columns (B..), shifting the rest left and making the new
    first column (what was column 2+count) a fresh period start."""
    last_col = week_columns(ws)[-1].col
    # A formula only ever refers to its own column or the one before it, so retranslating every
    # kept cell by the same offset before the shift keeps every reference lined up afterwards.
    translations = {}
    for row in ws.iter_rows(min_row=1, min_col=2 + count, max_col=last_col):
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("="):
                new_letter = get_column_letter(c.column - count)
                translations[(c.row, c.column)] = Translator(
                    c.value, origin=f"{get_column_letter(c.column)}{c.row}").translate_formula(f"{new_letter}{c.row}")
    for (r, col), f in translations.items():
        ws.cell(r, col).value = f
    ws.delete_cols(2, count)
    end = ws.cell(3, 2).value
    end = end.date() if hasattr(end, "date") else end
    first_friday = date(end.year, 1, 1) + timedelta(days=(4 - date(end.year, 1, 1).weekday()) % 7)
    ws.cell(1, 2).value = _hours_value(period, end, None, "A")   # the old previous column is gone:
    ws.cell(2, 2).value = (end - first_friday).days // 7 + 1     # this column restarts, like _add_column's first
    # Colour rules and column widths: shift left, then tidy exactly as restyle_added_columns does.
    rebuilt = ConditionalFormattingList()
    for cf in ws.conditional_formatting:
        parts = []
        for rng in cf.sqref.ranges:
            lo, hi = max(2, rng.min_col - count), max(2, rng.max_col - count)
            parts.append(f"{get_column_letter(lo)}{rng.min_row}:{get_column_letter(hi)}{rng.max_row}")
        for rule in cf.rules:
            rebuilt.add(" ".join(parts), rule)
    ws.conditional_formatting = rebuilt
    # Column widths: shift every definition left by the same amount (column A stays); the dict is
    # keyed by the letter of min, so it is rebuilt, not mutated in place. restyle_added_columns
    # (always run after this, in store.prepare_workbook) then normalizes the result the same way
    # it does for every sheet, shrunk or not.
    dims = ws.column_dimensions
    shifted = []
    for d in dims.values():
        if not (d.min and d.max):
            continue
        if d.min == 1:
            d.max = 1                                   # column A, however wide its old group was
        else:
            d.min = max(2, d.min - count)
            if d.max < 16384:
                d.max = max(2, d.max - count)
        if d.min <= d.max:
            shifted.append(d)
    dims.clear()
    for d in shifted:
        dims[get_column_letter(d.min)] = d


def ensure_first_week(wb, first: date) -> date | None:
    """Make every period sheet start at the week ending `first` - adds earlier columns if the
    sheet starts later, or deletes leading columns if it starts earlier.
    Returns the old first week end when columns were added, else None."""
    old_first = None
    for name in config.PERIOD_SHEETS:
        ws = wb[name]
        old = week_columns(ws)[0].end
        n = (old - first).days // 7
        if n > 0:
            _prepend_columns(ws, _PERIOD_OF[name], n)
            old_first = old
        elif n < 0:
            _remove_leading_columns(ws, _PERIOD_OF[name], -n)
    return old_first


def add_next_column(wb) -> date:
    ends = {_add_column(wb[name], _PERIOD_OF[name]) for name in config.PERIOD_SHEETS}
    assert len(ends) == 1, f"sheets out of step: {ends}"
    return ends.pop()


DASHED = Side(style="mediumDashed", color="FF000000")
RED_HOURS = PatternFill("solid", fgColor="FFFF0000")
_LAST_ROW = {"SC": 59, "AV": 52}


def _template_cols(ws):
    """(normal, end) template columns: BM = an ordinary column, BN = the original last one."""
    cols = {wc.end: wc.col for wc in week_columns(ws)}
    end = cols.get(config.TEMPLATE_WEEK)
    normal = cols.get(config.TEMPLATE_WEEK - timedelta(days=7))
    return normal, end


def _last_row(ws) -> int:
    return _LAST_ROW["SC"] if ws.title in config.SC.values() else _LAST_ROW["AV"]


def mark_period_start(ws, col: int) -> None:
    """Dashed lines on both sides of the column, from row 1 down - how the original marks a
    new month. The neighbours' touching edges are set too, because Excel draws
    a shared edge from either cell."""
    for row in range(1, _last_row(ws) + 1):
        c = ws.cell(row, col)
        b = c.border
        c.border = Border(left=DASHED, right=DASHED, top=b.top, bottom=b.bottom)
        if col > 2:
            p = ws.cell(row, col - 1)
            pb = p.border
            p.border = Border(left=pb.left, right=DASHED, top=pb.top, bottom=pb.bottom)
        n = ws.cell(row, col + 1)
        nb = n.border
        n.border = Border(left=DASHED, right=nb.right, top=nb.top, bottom=nb.bottom)


def mark_hours_restart(ws, col: int) -> None:
    ws.cell(1, col).fill = RED_HOURS


def _new_month(end: date, previous_end: date) -> bool:
    return (end.year, end.month) != (previous_end.year, previous_end.month)


def _red_hours(end: date, previous_end: date, period: str) -> bool:
    """Red HOURS where this sheet's hours restart (new month / quarter / year)."""
    return _period_start(end, period) != _period_start(previous_end, period)


def _dashed(end: date, previous_end: date, period: str) -> bool:
    """Dashed lines where the sheet's own period starts: new month / quarter / year."""
    return _period_start(end, period) != _period_start(previous_end, period)


def _clear_stray_dashes(ws, keep: set[int]) -> None:
    """Any dashed cell edge outside the period-start columns (and their neighbours' touching
    edges) goes back to the ordinary column (BM) look."""
    normal, _ = _template_cols(ws)
    if normal is None:
        return
    last_col = week_columns(ws)[-1].col
    for row in range(1, _last_row(ws) + 1):
        nb = ws.cell(row, normal).border
        for col in range(2, last_col + 2):
            c = ws.cell(row, col)
            b = c.border
            left, right = b.left, b.right
            if left.style == "mediumDashed" and col not in keep and (col - 1) not in keep:
                left = copy(nb.left)
            if right.style == "mediumDashed" and col not in keep and (col + 1) not in keep:
                right = copy(nb.right)
            if left is not b.left or right is not b.right:
                c.border = Border(left=left, right=right, top=b.top, bottom=b.bottom)


def unmark_period_start(ws, col: int) -> None:
    """Undo mark_period_start/mark_hours_restart: sides, neighbour edges and HOURS fill
    back to the ordinary column (BM) look."""
    normal, _ = _template_cols(ws)
    if normal is None:
        return
    for row in range(1, _last_row(ws) + 1):
        nb = ws.cell(row, normal).border
        c = ws.cell(row, col)
        b = c.border
        c.border = Border(left=copy(nb.left), right=copy(nb.right), top=b.top, bottom=b.bottom)
        if col > 2:
            p = ws.cell(row, col - 1)
            pb = p.border
            p.border = Border(left=pb.left, right=copy(nb.right), top=pb.top, bottom=pb.bottom)
        n = ws.cell(row, col + 1)
        nb2 = n.border
        n.border = Border(left=copy(nb.left), right=nb2.right, top=nb2.top, bottom=nb2.bottom)
    ws.cell(1, col).fill = copy(ws.cell(1, normal).fill)


def style_column(ws, col: int, period: str, previous_end: date) -> None:
    """Give an added column the look of an ordinary original column (BM), plus the new-period
    mark on Month/Qtr/Year sheets when this column starts a new month/quarter/year."""
    normal, _ = _template_cols(ws)
    if normal is not None:
        for row in range(1, ws.max_row + 1):
            src = ws.cell(row, normal)
            ws.cell(row, col)._style = copy(src._style) if src._style is not None else StyleArray()
    end = ws.cell(3, col).value
    end = end.date() if hasattr(end, "date") else end
    if period in ("month", "qtr", "year"):
        if _dashed(end, previous_end, period):
            mark_period_start(ws, col)
        if _red_hours(end, previous_end, period):
            mark_hours_restart(ws, col)


def _tidy_column_dims(ws, template: int, last: int) -> None:
    """Column definitions without overlaps, and the columns after the original last one
    (template) sized/styled like it - this drops the original's black column-wide style on BO."""
    dims = ws.column_dimensions

    def covering(col, exclude=None):
        return [d for d in dims.values() if d is not exclude and d.min and d.max and d.min <= col <= d.max]

    for key, d in list(dims.items()):
        if not (d.min and d.max):
            continue
        if d.min > template and d.max < 16384:                 # added/leftover entries after BN
            del dims[key]
        elif d.min == d.max and any(o.max > o.min for o in covering(d.min, exclude=d)):
            del dims[key]                                       # single entry overlapping a group
    base = next(iter(covering(template)), None)
    if base is None:
        return
    trailing = next((d for d in dims.values() if d.min and d.min > template and d.max == 16384), None)
    if trailing is not None:
        trailing.width = base.width                             # undo earlier width copies
    stop = trailing.min - 1 if trailing else last
    if stop > template:
        cd = dims[get_column_letter(template + 1)]
        cd.min, cd.max = template + 1, stop
        cd.width = base.width
        cd._style = copy(base._style)


def restyle_added_columns(wb) -> None:
    """Make every column after the original last one (TEMPLATE_WEEK) look like the original
    columns: BM's look, colour rules stretched, new-period marks, no end-of-sheet bars."""
    for name in config.PERIOD_SHEETS:
        ws = wb[name]
        period = _PERIOD_OF[name]
        cols = week_columns(ws)
        normal, end = _template_cols(ws)
        if end is None or normal is None:
            continue
        _tidy_column_dims(ws, end, cols[-1].col)
        if cols[-1].col > end:
            for row in range(1, ws.max_row + 1):          # BN no longer ends the sheet
                bn, bm = ws.cell(row, end), ws.cell(row, normal)
                if bn.border.right.style == "thick" and bm.border.right.style != "thick":
                    b = bn.border
                    bn.border = Border(left=b.left, right=copy(bm.border.right), top=b.top, bottom=b.bottom)
            for i, wc in enumerate(cols):
                if wc.col > end:
                    style_column(ws, wc.col, period, previous_end=cols[i - 1].end)
            _extend_conditional_formatting(ws, end, cols[-1].col)
        if period in ("month", "qtr", "year"):          # original columns too
            pairs = list(zip(cols, cols[1:]))
            for prev_wc, wc in pairs:                   # month-only marks left on Qtr sheets
                if _new_month(wc.end, prev_wc.end) and not _dashed(wc.end, prev_wc.end, period):
                    unmark_period_start(ws, wc.col)
            for prev_wc, wc in pairs:
                if _dashed(wc.end, prev_wc.end, period):
                    mark_period_start(ws, wc.col)
                if _red_hours(wc.end, prev_wc.end, period):
                    mark_hours_restart(ws, wc.col)
            unmark_period_start(ws, cols[0].col)        # first week column: no red, no dashes
            if period in ("qtr", "year"):
                _clear_stray_dashes(ws, {wc.col for p, wc in pairs if _dashed(wc.end, p.end, period)})
