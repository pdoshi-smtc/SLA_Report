"""Cell comments explaining which logged incidents (or direct entries) make up a downtime
number, on every Week/Month/Qtr/Year/Rolling 12 Months sheet, SC SA and AV & Other."""
from datetime import date, timedelta

from openpyxl.comments import Comment

from . import config
from .apply import _av_direct_hits
from .downtime import read_incidents, sc_hits
from .extend import _period_start
from .fill import LABELS
from .rolling import minus_12_months
from .weeks import week_columns

AUTHOR = "SLA Report"
_SUFFIXES = {1: "st", 2: "nd", 3: "rd"}
_TOLERANCE = 0.0001


def _ordinal(n: int) -> str:
    if 10 <= n % 100 <= 20:
        return f"{n}th"
    return f"{n}{_SUFFIXES.get(n % 10, 'th')}"


def _hours(v: float) -> str:
    return f"{v:.4f}".rstrip("0").rstrip(".") or "0"


def _date_text(d: date, with_year: bool) -> str:
    text = f"{_ordinal(d.day)} {d.strftime('%b')}"
    return f"{text} {d.year}" if with_year else text


def comment_text(entries: list[tuple], with_year: bool, total: float, is_average: bool = False) -> str:
    """entries: (date, hours) or (date, hours, label) tuples, earliest first. A single entry
    that exactly accounts for the cell skips the "Contributed to total" summary; an averaged
    (AV group) row always keeps it, since the cell is a fraction of the entry, not its sum.
    Matches: '3rd Nov 0.25 Hours downtime & 5th Nov 0.0833 Hours Contributed to total 0.3333
    Hours'."""
    def seg(i, entry):
        d, h, *rest = entry
        text = f"{_date_text(d, with_year)} {_hours(h)} Hours"
        if i == 0:
            text += " downtime"
        if rest:
            text += f" ({rest[0]})"
        return text

    if len(entries) == 1 and not is_average and abs(entries[0][1] - total) < _TOLERANCE:
        return seg(0, entries[0])
    parts = [seg(i, e) for i, e in enumerate(entries)]
    tail = "Average downtime" if is_average else "Contributed to total"
    return " & ".join(parts) + f" {tail} {_hours(total)} Hours"


def _window(period: str, end: date) -> tuple[date, date, bool]:
    """(start, end, start_is_exclusive), matching how each period sheet's own total is built."""
    if period == "week":
        return end - timedelta(days=6), end, False
    if period == "rolling":
        return minus_12_months(end), end, True
    return _period_start(end, period), end, False


def _in_window(d: date, start: date, end: date, exclusive: bool) -> bool:
    return (start < d if exclusive else start <= d) and d <= end


def _per_row_incidents(wb) -> tuple[dict, dict]:
    """row -> sorted [(date, hours), ...] from every logged incident, for SC and AV direct rows."""
    sc: dict[int, list] = {}
    av: dict[int, list] = {}
    for inc in read_incidents(wb[config.DOWNTIME_SHEET]):
        for row, h in sc_hits(inc).items():
            sc.setdefault(row, []).append((inc.date, h))
        for row, h in _av_direct_hits(inc).items():
            av.setdefault(row, []).append((inc.date, h))
    for mapping in (sc, av):
        for row in mapping:
            mapping[row].sort()
    return sc, av


def _direct_comment(entries_all, window, with_year, v) -> str:
    start, end, exclusive = window
    entries = [(d, h) for d, h in entries_all if _in_window(d, start, end, exclusive)]
    if entries:
        return comment_text(entries, with_year, v)
    return f"{_hours(v)} Hours entered directly (no matching incident logged)"


def _group_comment(sc_incidents, source_rows, window, with_year, v) -> str:
    start, end, exclusive = window
    entries = [(d, h, LABELS["sc"].get(r, str(r))) for r in source_rows
               for d, h in sc_incidents.get(r, []) if _in_window(d, start, end, exclusive)]
    entries.sort()
    if entries:
        return comment_text(entries, with_year, v, is_average=True)
    return f"{_hours(v)} Hours (average of the Smart Connectivity group; no matching incident logged)"


def apply_comments(wb) -> None:
    """Attach (or clear) a comment on every nonzero downtime cell across all 10 period sheets:
    the logged incidents behind it, or a note that it was entered directly."""
    sc_incidents, av_incidents = _per_row_incidents(wb)
    for sheets, rows, per_row, group_sources in (
            (config.SC, config.SC_ROWS, sc_incidents, None),
            (config.AV, list(config.AV_INPUT_ROWS), av_incidents, None),
            (config.AV, list(config.AV_GROUP_SOURCES), None, config.AV_GROUP_SOURCES)):
        for period, sheet_name in sheets.items():
            if period not in ("week", "month", "qtr", "year", "rolling"):
                continue
            ws = wb[sheet_name]
            with_year = period != "week"
            for row in rows:
                entries_all = (per_row or {}).get(row, [])
                for wc in week_columns(ws):
                    cell = ws.cell(row, wc.col)
                    v = cell.value
                    if not isinstance(v, (int, float)) or isinstance(v, bool) or not v:
                        cell.comment = None
                        continue
                    window = _window(period, wc.end)
                    if group_sources is not None:
                        text = _group_comment(sc_incidents, group_sources[row], window, with_year, v)
                    else:
                        text = _direct_comment(entries_all, window, with_year, v)
                    cell.comment = Comment(text, AUTHOR)
