from datetime import date

import pytest

from sla import output, rolling

END = date(2026, 11, 6)


def _row(rows, label):
    return [v for lab, v in rows if lab == label]


def test_rag_has_no_gap():
    assert output.rag(0.99935) == "orange"
    assert output.rag(0.9994) == "green"
    assert output.rag(0.99889) == "red"
    assert output.rag(0.9989) == "orange"


@pytest.fixture
def out(wb):
    rolling.rebuild_rolling(wb, date(2026, 12, 19))
    return output.compute_output(wb, END)


def test_compute_week45_matches_macro(out):
    assert out.week_no == 45
    assert _row(out.av, "Essentials1")[0][0] == pytest.approx(0.9993452, abs=1e-6)
    assert _row(out.av, "Smart Connectivity Overall (Weighted Avg)")[0][0] == pytest.approx(0.9999065, abs=1e-6)
    sc_data_rows = _row(out.sc, "• DATA")
    assert sc_data_rows[0][0] == pytest.approx(0.9997194, abs=1e-6)      # SC OVERALL DATA
    es1_data = sc_data_rows[2]                                           # ADVANCED, then ESSENTIALS1
    assert es1_data[0] == pytest.approx(0.9980357, abs=1e-6)
    assert es1_data[1] == pytest.approx(1 - 0.33 / 144)
    assert es1_data[3] == pytest.approx(1 - 2.33 / 7440)
    assert _row(out.sc, "ESSENTIALS1") == [None]


def test_write_output_sheet_formats_and_colours(wb, out):
    output.write_output_sheet(wb, out, "", "")
    ws = wb.worksheets[0]
    assert ws.title == "SLA Output"
    assert ws["B1"].value == "Week 45"
    assert ws["A10"].value == "Essentials1"
    assert ws["B10"].number_format == "0.0000%"
    assert ws["B10"].fill.fgColor.rgb == "FFFFC000"
    assert ws["J11"].fill.fgColor.rgb == "FFFF0000"
    assert "No Movement this Week" in ws["A31"].value
    output.write_output_sheet(wb, out, "Custom AV note", "")
    assert [s.title for s in wb.worksheets].count("SLA Output") == 1
    assert "Custom AV note" in wb.worksheets[0]["A31"].value


def test_write_output_sheet_remembers_the_date(wb, out):
    assert output.last_output_date(wb) is None            # nothing generated yet
    output.write_output_sheet(wb, out, "", "")
    assert output.last_output_date(wb) == END
