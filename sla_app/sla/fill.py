"""Week entry and Month/Qtr/Year running totals (port of Fill_DATA_FROM_WEEK)."""
from . import config
from .weeks import week_columns

LABELS = {"sc": {}, "av": dict(config.AV_INPUT_ROWS)}
for _group, _rows in config.SC_GROUPS:
    for _row, _svc in zip(_rows, ("DATA", "SMS", "VOICE")):
        LABELS["sc"][_row] = f"{_group} {_svc}"


def _num(v):
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return float(v)
    return None


def parse_hours(raw: dict, prefix: str, rows: list[int], max_hours: float) -> dict[int, float]:
    """Form values -> hours. Blank counts as 0 (the whole week is being entered)."""
    out = {}
    for row in rows:
        text = str(raw.get(f"{prefix}_{row}", "") or "").strip()
        if text == "":
            out[row] = 0.0
            continue
        try:
            value = float(text)
        except ValueError:
            value = -1
        if not 0 <= value <= max_hours:
            label = LABELS.get(prefix, {}).get(row, f"{prefix}_{row}")
            raise ValueError(f"{label}: enter a number between 0 and {max_hours:g}")
        out[row] = value
    return out


def av_group_averages(sc: dict[int, float]) -> dict[int, float]:
    return {av_row: round(sum(sc.get(r, 0.0) for r in src) / len(src), 4)
            for av_row, src in config.AV_GROUP_SOURCES.items()}


def read_week(wb, col: int) -> dict:
    sc_ws, av_ws = wb[config.SC["week"]], wb[config.AV["week"]]
    return {"sc": {r: _num(sc_ws.cell(r, col).value) for r in config.SC_ROWS},
            "av": {r: _num(av_ws.cell(r, col).value) for r in config.AV_ROWS}}


def write_week(wb, col: int, sc: dict[int, float], av_inputs: dict[int, float]) -> None:
    sc_ws, av_ws = wb[config.SC["week"]], wb[config.AV["week"]]
    for row in config.SC_ROWS:
        c = sc_ws.cell(row, col)
        c.value = round(float(sc.get(row, 0.0)), 4)
        c.number_format = config.FMT_HOURS
    values = {r: round(float(av_inputs.get(r, 0.0)), 4) for r in config.AV_INPUT_ROWS}
    values.update(av_group_averages(sc))
    for row, v in values.items():
        c = av_ws.cell(row, col)
        c.value = v
        c.number_format = config.FMT_HOURS
    rebuild_periods(wb)


def fill_to_today(wb, today) -> None:
    """Weeks ending on or before `today` that were never entered count as 0 h downtime
    (AV group rows get the SC averages). Later weeks stay blank. Then rebuild the totals."""
    sc_ws, av_ws = wb[config.SC["week"]], wb[config.AV["week"]]
    for wc in week_columns(sc_ws):
        if wc.end > today:
            continue
        for row in config.SC_ROWS:
            if _num(sc_ws.cell(row, wc.col).value) is None:
                sc_ws.cell(row, wc.col).value = 0.0
                sc_ws.cell(row, wc.col).number_format = config.FMT_HOURS
        sc = {r: _num(sc_ws.cell(r, wc.col).value) for r in config.SC_ROWS}
        fallback = av_group_averages(sc)
        for row in config.AV_ROWS:
            if _num(av_ws.cell(row, wc.col).value) is None:
                av_ws.cell(row, wc.col).value = fallback.get(row, 0.0)
                av_ws.cell(row, wc.col).number_format = config.FMT_HOURS
    rebuild_periods(wb)


def _period_keys(d):
    return (d.year, d.month), (d.year, (d.month - 1) // 3), d.year


def _rebuild_group(wb, sheets: dict, rows: list[int]) -> None:
    week = wb[sheets["week"]]
    targets = [wb[sheets["month"]], wb[sheets["qtr"]], wb[sheets["year"]]]
    cols = week_columns(week)
    for row in rows:
        cums = [0.0, 0.0, 0.0]
        # Period each running total belongs to. Comparing against this (not the previous
        # column) means a blank week at the start of a period still restarts the total.
        cum_keys = [None, None, None]
        for wc in cols:
            val = _num(week.cell(row, wc.col).value)
            if val is None:
                for t in targets:
                    t.cell(row, wc.col).value = None
                continue
            now = _period_keys(wc.end)
            cums = [cums[k] + val if now[k] == cum_keys[k] else val for k in range(3)]
            cum_keys = list(now)
            for t, cum in zip(targets, cums):
                c = t.cell(row, wc.col)
                c.value = round(cum, 4)
                c.number_format = config.FMT_HOURS


def rebuild_periods(wb) -> None:
    _rebuild_group(wb, config.SC, config.SC_ROWS)
    _rebuild_group(wb, config.AV, config.AV_ROWS)
