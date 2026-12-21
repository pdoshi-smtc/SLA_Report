"""SLA Output: availability for a week across Week/MTD/QTD/YTD/Rolling (port of Generate_SLA_Downtime,
with the RAG gap fixed and 4-decimal percentages)."""
from dataclasses import dataclass
from datetime import date, datetime

from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from . import config
from .hours import cell_number, column_hours
from .weeks import find_by_date

PERIODS = ["week", "month", "qtr", "year", "rolling"]
B = "• "

# AV output rows: (label, availability row on the AV sheets); None row = computed average
AV_LAYOUT = [
    ("AirVantage Platform", 33), (B + "SIM and Connectivity Management", 34), (B + "Device Management", 35),
    (B + "AirVantage UI / API", 36), (B + "Cloud Connector Data Push", 37),
    ("Smart Connectivity Overall (Weighted Avg)", None),
    ("Advanced", 40), ("Essentials1", 41), ("Essentials2", 42), ("Essentials3", 43), ("Essentials4", 44),
    ("Essentials5", 45), ("Premium Services", 46),
    ("Carrier+ NAM", 48), ("Carrier+ EMEA", 49), ("Broadband Access", 50), ("ALMS", 51),
    ("AirLink Mobility Manager", 52),
]
SMART_SOURCES = [40, 41, 42, 43, 44, 45, 46]

# SC output rows (sheet rows 2..29): (label, None heading | list of availability rows to average)
SC_LAYOUT = [
    ("SC OVERALL (Weighted)", None),
    (B + "DATA", [37, 41, 45, 49, 53, 55, 59]), (B + "SMS", [38, 42, 46, 50, 56]), (B + "VOICE", [39, 43, 47, 51, 57]),
    ("ADVANCED", None), (B + "DATA", [37]), (B + "SMS", [38]), (B + "VOICE", [39]),
    ("ESSENTIALS1", None), (B + "DATA", [41]), (B + "SMS", [42]), (B + "VOICE", [43]),
    ("ESSENTIALS2", None), (B + "DATA", [45]), (B + "SMS", [46]), (B + "VOICE", [47]),
    ("ESSENTIALS3", None), (B + "DATA", [49]), (B + "SMS", [50]), (B + "VOICE", [51]),
    ("ESSENTIALS4", None), (B + "DATA", [53]),
    ("ESSENTIALS5", None), (B + "DATA", [55]), (B + "SMS", [56]), (B + "VOICE", [57]),
    ("Premium Service", None), (B + "DATA", [59]),
]

DEFAULT_NOTE_AV = "No Movement this Week"
DEFAULT_NOTE_SC = "As there was no downtime, there was no change with the overall report"

GREEN, ORANGE, RED = "FF00B050", "FFFFC000", "FFFF0000"
BLUE, LIGHT_BLUE, WHITE, YELLOW = "FF0070C0", "FF61CBF3", "FFFFFFFF", "FFFFFF00"


@dataclass
class Output:
    week_no: int
    end: date
    av: list
    sc: list


def rag(v: float) -> str:
    if v >= config.GREEN_MIN:
        return "green"
    if v >= config.ORANGE_MIN:
        return "orange"
    return "red"


def availability(ws, row: int, col: int, downtime_offset: int) -> float:
    """1 - downtime / hours; blank downtime counts as 0."""
    v = ws.cell(row - downtime_offset, col).value
    dt = float(v) if isinstance(v, (int, float)) and not isinstance(v, bool) else 0.0
    return 1 - dt / column_hours(ws, col)


def compute_output(wb, end: date) -> Output:
    sc_ws = [wb[config.SC[p]] for p in PERIODS]
    av_ws = [wb[config.AV[p]] for p in PERIODS]
    sc_cols = [find_by_date(ws, end) for ws in sc_ws]
    av_cols = [find_by_date(ws, end) for ws in av_ws]

    def av_vals(avail_row):
        return [availability(ws, avail_row, c, 29) for ws, c in zip(av_ws, av_cols)]

    def sc_vals(avail_rows):
        return [sum(availability(ws, r, c, 32) for r in avail_rows) / len(avail_rows)
                for ws, c in zip(sc_ws, sc_cols)]

    smart = [sum(col) / len(col) for col in zip(*(av_vals(r) for r in SMART_SOURCES))]
    av = [(label, smart if row is None else av_vals(row)) for label, row in AV_LAYOUT]
    sc = [(label, None if rows is None else sc_vals(rows)) for label, rows in SC_LAYOUT]
    week_no = int(cell_number(sc_ws[0], 2, sc_cols[0]))
    return Output(week_no=week_no, end=end, av=av, sc=sc)


def _fill(color):
    return PatternFill("solid", fgColor=color)


def last_output_date(wb) -> date | None:
    """The week-ending date the SLA Output sheet currently shows, or None if it hasn't been
    generated yet. Used to reopen the page on whatever was last searched."""
    if config.OUTPUT_SHEET not in wb.sheetnames:
        return None
    v = wb[config.OUTPUT_SHEET].cell(1, 7).value
    if isinstance(v, datetime):
        return v.date()
    return v if isinstance(v, date) else None


def write_output_sheet(wb, out: Output, notes_av: str, notes_sc: str) -> None:
    if config.OUTPUT_SHEET in wb.sheetnames:
        del wb[config.OUTPUT_SHEET]
    ws = wb.create_sheet(config.OUTPUT_SHEET, 0)
    wb.active = 0
    ws.cell(1, 7).value = out.end                          # week-ending date, for "reopen last search"
    ws.cell(1, 7).number_format = "mm-dd-yyyy"
    ws.cell(1, 7).font = Font(name="Calibri", size=8, color="FF999999")

    headers = ["SOLUTIONS / SERVICES", f"Week {out.week_no}", "Month to Date", "Qtr to Date",
               "Year to Date", "Rolling 12 Months"]
    white_side = Side(style="thin", color=WHITE)
    white_border = Border(left=white_side, right=white_side, top=white_side, bottom=white_side)
    base_font = "Calibri"

    def label_cell(cell, text, bold=False, italic=False, color=BLUE):
        cell.value = text
        cell.fill = _fill(color)
        cell.font = Font(name=base_font, size=11, color=WHITE, bold=bold, italic=italic)
        cell.alignment = Alignment(horizontal="left", vertical="center")
        cell.border = white_border

    def value_cell(cell, v):
        cell.value = v
        cell.number_format = config.FMT_PCT
        cell.fill = _fill({"green": GREEN, "orange": ORANGE, "red": RED}[rag(v)])
        cell.font = Font(name=base_font, size=11, color=WHITE)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = white_border

    for first_col in (1, 9):
        for i, h in enumerate(headers):
            c = ws.cell(1, first_col + i)
            label_cell(c, h, bold=True)
            if i:
                c.alignment = Alignment(horizontal="center", vertical="center")

    for c in range(1, 7):
        ws.cell(2, c).fill = _fill(BLUE)
        ws.cell(2, c).border = white_border
    for i, (label, vals) in enumerate(out.av):
        r = 3 + i
        highlight = label in ("AirVantage Platform", "Smart Connectivity Overall (Weighted Avg)")
        label_cell(ws.cell(r, 1), label, bold=highlight, italic=highlight, color=LIGHT_BLUE if highlight else BLUE)
        for k, v in enumerate(vals):
            value_cell(ws.cell(r, 2 + k), v)

    for i, (label, vals) in enumerate(out.sc):
        r = 2 + i
        if vals is None:
            for c in range(9, 15):
                label_cell(ws.cell(r, c), label if c == 9 else None, bold=True)
        else:
            label_cell(ws.cell(r, 9), label)
            for k, v in enumerate(vals):
                value_cell(ws.cell(r, 10 + k), v)

    black = Side(style="thin", color="FF000000")
    for col, note, default in ((1, notes_av, DEFAULT_NOTE_AV), (9, notes_sc, DEFAULT_NOTE_SC)):
        c = ws.cell(31, col)
        c.value = "NOTES for the week:\n\n" + (note.strip() or default)
        c.fill = _fill(YELLOW)
        c.font = Font(name=base_font, size=11, bold=True, color="FF000000")
        c.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        c.border = Border(left=black, right=black, top=black, bottom=black)

    ws.column_dimensions["A"].width = 38
    for letter in "BCDEFJKLMN":
        ws.column_dimensions[letter].width = 15
    for letter in "GH":
        ws.column_dimensions[letter].width = 3
    ws.column_dimensions["I"].width = 31
    for r in range(2, 30):
        ws.row_dimensions[r].height = 20
    ws.row_dimensions[1].height = 28
    ws.row_dimensions[31].height = 100
