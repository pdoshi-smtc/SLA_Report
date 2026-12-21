"""Cell comments explaining which logged incidents (or direct entries) make up a downtime
number, on every Week/Month/Qtr/Year/Rolling 12 Months sheet, SC SA and AV & Other."""
from datetime import date

from openpyxl.comments import Comment

from . import config
from .apply import _av_direct_hits
from .downtime import read_incidents, sc_hits
from .extend import _period_start
from .rolling import minus_12_months
from .weeks import week_columns

AUTHOR = "SLA Report"
_SUFFIXES = {1: "st", 2: "nd", 3: "rd"}


def _ordinal(n: int) -> str:
    if 10 <= n % 100 <= 20:
        return f"{n}th"
    return f"{n}{_SUFFIXES.get(n % 10, 'th')}"


def _hours(v: float) -> str:
    return f"{v:.4f}".rstrip("0").rstrip(".") or "0"


def _date_text(d: date, with_year: bool) -> str:
    text = f"{_ordinal(d.day)} {d.strftime('%b')}"
    return f"{text} {d.year}" if with_year else text


def comment_text(entries: list[tuple[date, float]], with_year: bool) -> str:
    """entries: (date, hours) pairs, earliest first. Matches the format:
    '3rd Nov 0.25 Hours downtime & 5th Nov 0.0833 Hours Contributed to total 0.3333 Hours'."""
    parts = []
    for i, (d, h) in enumerate(entries):
        seg = f"{_date_text(d, with_year)} {_hours(h)} Hours"
        if i == 0:
            seg += " downtime"
        parts.append(seg)
    total = _hours(round(sum(h for _, h in entries), 4))
    return " & ".join(parts) + f" Contributed to total {total} Hours"


def _window(period: str, end: date) -> tuple[date, date, bool]:
    """(start, end, start_is_exclusive), matching how each period sheet's own total is built."""
    if period == "week":
        from datetime import timedelta
        return end - timedelta(days=6), end, False
    if period == "rolling":
        return minus_12_months(end), end, True
    return _period_start(end, period), end, False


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


def apply_comments(wb) -> None:
    """Attach (or clear) a comment on every direct-input downtime cell across all 10 period
    sheets: the logged incidents that add up to it, or a note that it was entered directly."""
    sc_incidents, av_incidents = _per_row_incidents(wb)
    for sheets, rows, per_row in ((config.SC, config.SC_ROWS, sc_incidents),
                                  (config.AV, list(config.AV_INPUT_ROWS), av_incidents)):
        for period, sheet_name in sheets.items():
            if period not in ("week", "month", "qtr", "year", "rolling"):
                continue
            ws = wb[sheet_name]
            with_year = period != "week"
            for row in rows:
                entries_all = per_row.get(row, [])
                for wc in week_columns(ws):
                    cell = ws.cell(row, wc.col)
                    v = cell.value
                    if not isinstance(v, (int, float)) or isinstance(v, bool) or not v:
                        cell.comment = None
                        continue
                    start, end, exclusive = _window(period, wc.end)
                    entries = [(d, h) for d, h in entries_all
                               if (start < d if exclusive else start <= d) and d <= end]
                    if entries:
                        cell.comment = Comment(comment_text(entries, with_year), AUTHOR)
                    else:
                        cell.comment = Comment(
                            f"{_hours(v)} Hours entered directly (no matching incident logged)", AUTHOR)
