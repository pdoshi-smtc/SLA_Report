"""Find week columns by week number + year or by a date inside the week."""
from dataclasses import dataclass
from datetime import date, datetime, timedelta

from .hours import cell_number


class WeekNotFound(ValueError):
    pass


@dataclass(frozen=True)
class WeekCol:
    col: int
    week: int
    end: date


def _as_date(v):
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    return None


def week_columns(ws) -> list[WeekCol]:
    cols = []
    for col in range(2, ws.max_column + 1):
        end = _as_date(ws.cell(3, col).value)
        if end is None:
            continue
        try:
            week = int(cell_number(ws, 2, col))
        except ValueError:
            week = 0
        cols.append(WeekCol(col, week, end))
    return cols


def find_by_date(ws, end: date) -> int:
    for wc in week_columns(ws):
        if wc.end == end:
            return wc.col
    raise WeekNotFound(f"Week ending {end:%m-%d-%Y} is not in sheet '{ws.title.strip()}'.")


MAX_EXTEND_WEEKS = 53


def week_end(week: int, year: int) -> date:
    """Week 1 ends on the year's first Friday; week N ends 7*(N-1) days later."""
    first = date(year, 1, 1)
    first_friday = first + timedelta(days=(4 - first.weekday()) % 7)
    end = first_friday + timedelta(days=7 * (week - 1))
    if not 1 <= week <= 53 or end.year != year:
        raise WeekNotFound(f"Week {week} of {year} does not exist.")
    return end


def ensure_week(wb, end: date) -> WeekCol:
    """Return the column for week-ending `end`, adding columns to all sheets if needed."""
    from . import config, extend

    ws = wb[config.SC["week"]]
    cols = week_columns(ws)
    last = cols[-1].end
    if end <= last:
        for wc in cols:
            if wc.end == end:
                return wc
        raise WeekNotFound(f"Week ending {end:%m-%d-%Y} is not in the workbook.")
    if (end - last).days % 7 or (end - last).days > 7 * MAX_EXTEND_WEEKS:
        raise WeekNotFound(
            f"Week ending {end:%m-%d-%Y} is too far ahead (max {MAX_EXTEND_WEEKS} weeks past {last:%m-%d-%Y}).")
    while extend.add_next_column(wb) < end:
        pass
    return week_columns(ws)[-1]


def resolve_week(ws, week: int, year: int, wb=None) -> WeekCol:
    for wc in week_columns(ws):
        if wc.week == week and wc.end.year == year:
            return wc
    if wb is not None:
        ensure_week(wb, week_end(week, year))
        return resolve_week(ws, week, year)
    raise WeekNotFound(f"Week {week} of {year} is not in the workbook.")


def parse_mdy(text: str) -> date:
    """MM-DD-YYYY (typed) or YYYY-MM-DD (from the calendar picker)."""
    for fmt in ("%m-%d-%Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(str(text).strip(), fmt).date()
        except ValueError:
            continue
    raise WeekNotFound(f"'{text}' is not a valid date. Pick a date from the calendar.")


def resolve_date(ws, text: str, wb=None) -> WeekCol:
    d = parse_mdy(text)
    for wc in week_columns(ws):
        if wc.end - timedelta(days=6) <= d <= wc.end:
            return wc
    if wb is not None:
        ensure_week(wb, d + timedelta(days=(4 - d.weekday()) % 7))
        return resolve_date(ws, text)
    raise WeekNotFound(f"No week in the workbook contains {d:%m-%d-%Y}.")
