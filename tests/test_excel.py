"""Tests for the Excel report. The recalculation test needs LibreOffice (soffice) and is skipped without it."""
import io
import os
import pathlib
import shutil
import subprocess
import sys

import numpy as np
import openpyxl
import pytest

sys.path.insert(0, os.path.dirname(__file__))
import excel_report as xr  # noqa: E402
import grade_engine as ge  # noqa: E402
from test_engine import GS, IC, dataset  # noqa: E402

FORMULA = """K = 1
H = 2 * K + 0.5
A = max(Exam_1, 80) + min(Quiz_1, Quiz_2) + sum(Quiz_1, Quiz_2, 1) + mean(Quiz_1, Quiz_2)
B = round(Exam_1 / 3, 1) + abs(-Exam_1) + floor(Exam_1 / 7) + ceil(Exam_1 / 7) + clip(Exam_1, 0, 75)
C = where(Exam_1 >= 80, 1, 0) + where((Exam_1 > 50) & (Quiz_1 > 9), 10, 0) + where((Exam_1 > 95) | (Quiz_2 > 8), 100, 0)
D = Exam_1 / class_max(Exam_1) * 100 + class_mean(Quiz_2)
E = drop_lowest(K, Quiz_1, Quiz_2) + drop_lowest(0, Session_1, Total)
G = -Exam_1 ** 2 + (Exam_1 - Quiz_1) - (Quiz_1 - Quiz_2) / (2 - 1) + 2 ** 3 ** 2 + Exam_1 % 7 + Exam_1 // 7
I = 1 < Exam_1 <= 90
Z = Exam_1 / (Quiz_2 - Quiz_2)
M = class_max(A) + class_mean(Quiz_2)
N = A / M
A = A * 2
P = drop_lowest(1, Quiz_2, Exam_1, Quiz_1) + A
export(A, N, K, Quiz_2, Session_1)
"""
SAMPLE = pathlib.Path(__file__).with_name("ece50024_sample.csv")


def var_sheet(wb, label):
    """(header, first data row) of a formula line's sheet."""
    ws = wb[label]
    return ws, [c.value for c in ws[2]], 3


def table_header(ws):
    """Header of the table at the top left (stops at the first empty header cell)."""
    out = []
    for c in ws[1]:
        if c.value is None:
            break
        out.append(c.value)
    return out


def sources(ic=False):
    out = [{"name": "Course_grades.csv", "data": GS, "label": "Gradescope"}]
    if ic:
        out.append({"name": "iclicker_export.csv", "data": IC, "label": "iClicker"})
    return out


def build(ds, formula, decimals=3, sort_by="A", poison=None, ic=True, srcs=None):
    res = ge.run_formula(formula, ge.formula_inputs(ds), len(ds.students))
    if poison is not None:
        orig, xr._cached = xr._cached, (lambda v: poison)
    try:
        data = xr.build_report(ds, res, formula, decimals, sort_by, [("App version", ge.APP_VERSION)],
                               srcs if srcs is not None else sources(ic))
    finally:
        if poison is not None:
            xr._cached = orig
    return res, data


GS_ONLY = FORMULA.replace("drop_lowest(0, Session_1, Total)", "0").replace(", Session_1)", ")")


def test_sheet_order_and_raw_files():
    ds = dataset(ic=True)
    res, data = build(ds, FORMULA)
    wb = openpyxl.load_workbook(io.BytesIO(data))
    assert wb.sheetnames == ["Exported Grades", "A (line 3)", "B", "C", "D", "E", "G", "I", "Z", "N", "A (line 13)",
                             "P", "Course_grades", "iclicker_export", "Settings & log"]
    raw = list(wb["Course_grades"].iter_rows(values_only=True))
    assert raw[0][:5] == ("First Name", "Last Name", "SID", "Email", "Exam 1")
    assert raw[1][2] == "012345678" and raw[2][2] == "000000123"     # SIDs stay text
    assert raw[1][4] == 90 and raw[2][4] == 70.5                       # scores are numbers
    assert raw[1][3] == "ANN@example.edu "                              # exactly as uploaded
    ic_raw = list(wb["iclicker_export"].iter_rows(values_only=True))
    assert ic_raw[1][0] == "Possible Points"


def test_every_number_is_a_reference():
    ds = dataset()
    res, data = build(ds, GS_ONLY, ic=False)
    wb = openpyxl.load_workbook(io.BytesIO(data))
    for ws in wb.worksheets:
        if ws.title in ("Course_grades", "Settings & log", "Exported Grades"):
            continue
        for row in ws.iter_rows(min_row=2):
            for c in row:
                assert not isinstance(c.value, (int, float)), (ws.title, c.coordinate, c.value)
    ws, head, first = var_sheet(wb, "C")
    assert head[:6] == ["Last Name", "First Name", "Email", "Exam_1", "Quiz_1", "Quiz_2"] and head[6] == "C"
    assert ws.cell(row=first, column=7).value == f"=IF(D{first}>=80,1,0)+IF(AND(D{first}>50,E{first}>9),10,0)" \
        f"+IF(OR(D{first}>95,F{first}>8),100,0)"
    assert ws.cell(row=first, column=4).value == "='Course_grades'!E2"
    assert ws.cell(row=first, column=6).value == "='Course_grades'!M2+0"   # blank in upload -> 0
    assert ws["A1"].value.startswith("Line 5:  C = ")
    ws, head, first = var_sheet(wb, "A (line 13)")
    assert head[3] == "A (line 3)" and ws.cell(row=first, column=4).value == "='A (line 3)'!G3"
    ws, head, first = var_sheet(wb, "P")
    assert head[3:6] == ["Quiz_2", "Exam_1", "Quiz_1"]
    assert head[6] == "A (line 13)" and ws.cell(row=first, column=8).value.startswith(f"=ROUND(SUM(D{first}:F{first})-SUMPRODUCT(SMALL(")
    log = [tuple(r) for r in wb["Settings & log"].iter_rows(values_only=True)]
    assert log[0][0] == "Settings" and log[1][:4] == ("Name", "Value", "Line", "Formula")
    assert log[2][:3] == ("K", 1, 1) and log[3][0] == "H" and str(log[3][1]).startswith("=2*'Settings & log'!$B$3")
    flat = " ".join(str(x) for r in log for x in r if x is not None)
    assert "Functions used" in flat and "drop_lowest(k, a, b, ...)" in flat and "Values only" not in flat
    eg = wb["Exported Grades"]
    hdr = table_header(eg)
    # fixed values in the uploaded order (Ann, then Bob), rounded to 3 places
    assert [eg.cell(row=r, column=1).value for r in (2, 3)] == ["Ann", "Bob"]
    a_vals = [eg.cell(row=r, column=hdr.index("A") + 1).value for r in (2, 3)]
    assert a_vals == pytest.approx(list(ge._round_half_up(res.values["A"], 3)))
    assert eg.cell(row=2, column=3).value == "012345678"
    # curve, letter scale, stats and charts to the right, as formulas over the Curved Grade column
    assert hdr[-2:] == ["Curved Grade", "Letter Grade"]
    p = _panel(eg)
    raw_col, cur_col = xr.xl_col_to_name(hdr.index("A")), xr.xl_col_to_name(len(hdr) - 2)
    raw_t, cur_t = p["Stats of A"], p["Stats of Curved Grade"]
    assert eg.cell(row=raw_t.row + 1, column=raw_t.column + 1).value == f"=AVERAGE(${raw_col}$2:${raw_col}$3)"
    assert eg.cell(row=cur_t.row + 1, column=cur_t.column + 1).value == f"=AVERAGE(${cur_col}$2:${cur_col}$3)"
    assert len(eg._charts) == 2
    assert eg.auto_filter.ref == "A1:" + xr.xl_col_to_name(len(hdr) - 1) + "3"


def test_unsupported_piece_falls_back_to_values_and_says_so():
    ds = dataset()
    res, data = build(ds, "Q = drop_lowest(1, Quiz_1, Quiz_2, Quiz_1)", sort_by="Q", ic=False)
    wb = openpyxl.load_workbook(io.BytesIO(data))
    flat = " ".join(str(x) for r in wb["Settings & log"].iter_rows(values_only=True) for x in r if x)
    assert "Values only" in flat and "Q (line 1)" in flat
    ws, head, first = var_sheet(wb, "Q")
    assert ws.cell(row=first, column=head.index("Q") + 1).value == 20


def _recalc(data, tmp_path):
    profile = tmp_path / "profile" / "user"
    profile.mkdir(parents=True)
    (profile / "registrymodifications.xcu").write_text(
        '<?xml version="1.0" encoding="UTF-8"?><oor:items xmlns:oor="http://openoffice.org/2001/registry" '
        'xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
        '<item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="OOXMLRecalcMode" oor:op="fuse">'
        '<value>0</value></prop></item></oor:items>')
    src = tmp_path / "in.xlsx"
    src.write_bytes(data)
    subprocess.run(["soffice", f"-env:UserInstallation={(tmp_path / 'profile').as_uri()}", "--headless", "--calc",
                    "--convert-to", "xlsx", "--outdir", str(tmp_path / "out"), str(src)],
                   check=True, capture_output=True, timeout=180)
    return openpyxl.load_workbook(tmp_path / "out" / "in.xlsx", data_only=True)


def _compare(ds, res, wb, decimals):
    n = len(ds.students)
    names = [s["name"] for s in res.steps]
    checked = 0
    for step in res.steps:
        if np.ndim(step["value"]) == 0:
            continue
        label = step["name"] if names.count(step["name"]) == 1 else f"{step['name']} (line {step['line']})"
        ws, head, first = var_sheet(wb, label)
        col = len(head) - 1 - head[::-1].index(step["name"])   # the result column
        for r in range(n):
            got, exp = ws.cell(row=first + r, column=col + 1).value, step["value"][r]
            if np.isfinite(exp):
                assert got == pytest.approx(exp, abs=1e-9), (label, r, got, exp)
                checked += 1
            else:
                assert str(got).startswith("#"), (label, r)
    settings = {}
    for r in wb["Settings & log"].iter_rows(min_row=3, values_only=True):
        if r[0] is None:
            break
        settings[r[0]] = r[1]
    for step in res.steps:
        if np.ndim(step["value"]) == 0:
            assert settings[step["name"]] == pytest.approx(step["value"])
    fg = wb["Exported Grades"]
    fh = table_header(fg)
    out = ge.build_results(ds, res)
    emails = list(out["Email"])
    for row in fg.iter_rows(min_row=2, max_row=n + 1, values_only=True):
        i = emails.index(row[fh.index("Email")].strip().lower())
        for col in out.columns[len(ds.students.columns):]:
            exp = ge._round_half_up(np.array([out[col].iloc[i]]), decimals)[0]
            if np.isfinite(exp):
                assert row[fh.index(col)] == pytest.approx(exp), (col, i)
    return checked


@pytest.mark.skipif(shutil.which("soffice") is None, reason="LibreOffice not installed")
def test_excel_recalculates_to_the_same_numbers(tmp_path):
    """Write wrong cached values, let LibreOffice recalculate every formula, and compare with the app."""
    ds = dataset(ic=True)
    res, data = build(ds, FORMULA, poison=12345.0)
    assert _compare(ds, res, _recalc(data, tmp_path), 3) > 20


@pytest.mark.skipif(shutil.which("soffice") is None or not SAMPLE.exists(),
                    reason="needs LibreOffice and the (uncommitted) sample export")
@pytest.mark.parametrize("drop", [3, 6])
def test_preset_report_recalculates(tmp_path, drop):
    ds = ge.build_dataset(ge.load_gradescope(SAMPLE.read_bytes()))
    formula = ge.PRESET_ECE50024.replace("DROP = 6", f"DROP = {drop}")
    res, data = build(ds, formula, decimals=2, sort_by="Final_Grade", poison=12345.0,
                      srcs=[{"name": SAMPLE.name, "data": SAMPLE.read_bytes(), "label": "Gradescope"}])
    wb = _recalc(data, tmp_path)
    assert _compare(ds, res, wb, 2) == 4 * len(ds.students)
    # the summary next to Exported Grades is recalculated from the table's own values (no curve by default)
    eg = wb["Exported Grades"]
    p = _panel(eg)
    get = lambda label: eg.cell(row=p[label].row, column=p[label].column + 1).value  # noqa: E731
    final = ge._round_half_up(res.values["Final_Grade"], 2)
    assert get("Average") == pytest.approx(final.mean()) and get("Median") == pytest.approx(np.median(final))
    assert get("Students") == len(final) and get("Std dev") == pytest.approx(np.std(final))
    assert get("Average GPA") == pytest.approx(np.mean([xr.letter_for(v)[2] for v in final]))
    assert sum(_hist_counts(eg, p["Stats of Final_Grade"])) == len(final)
    assert sum(_hist_counts(eg, p["Stats of Curved Grade"])) == len(final)
    assert openpyxl.load_workbook(io.BytesIO(data)).defined_names["DROP"] is not None


# ---------- curve and letter grades on Exported Grades ----------
def _hist_counts(ws, title_cell):
    """Counts of the histogram table beside a stats block (stops at the first empty row)."""
    out, r = [], title_cell.row + 1
    while ws.cell(row=r, column=title_cell.column + 3).value is not None:
        out.append(ws.cell(row=r, column=title_cell.column + 4).value)
        r += 1
    return out


def _panel(eg):
    """Find the side panel's cells by their labels."""
    cells = {}
    for row in eg.iter_rows():
        for c in row:
            if isinstance(c.value, str):
                cells.setdefault(c.value, c)
    return cells


def test_curve_and_letter_columns_are_formulas_with_editable_inputs():
    ds = dataset()
    res, data = build(ds, "Final_Grade = Exam_1 + Quiz_1 / 2\nexport(Exam_1, Final_Grade)", decimals=2,
                      sort_by="Final_Grade", ic=False)
    wb = openpyxl.load_workbook(io.BytesIO(data))
    eg = wb["Exported Grades"]
    hdr = table_header(eg)
    assert hdr[-4:] == ["Exam_1", "Final_Grade", "Curved Grade", "Letter Grade"]
    curved = eg.cell(row=2, column=len(hdr) - 1).value
    assert curved == '=IF(ISNUMBER(F2),ROUND(Curve_Full_Score*(MAX(F2,0)/Curve_Full_Score)^Curve_Exponent,2),"")'
    assert "INDEX(Scale_Letters,MATCH(SUMPRODUCT(MAX((Scale_Minimum<=G2)" in eg.cell(row=2, column=len(hdr)).value
    for nm in ("Curve_Exponent", "Curve_Full_Score", "Scale_Letters", "Scale_Minimum", "Scale_Points"):
        assert nm in wb.defined_names
    p = _panel(eg)
    assert p["Average GPA"] and p["Letter"] and p["Stats of Final_Grade"] and p["Stats of Curved Grade"]
    assert len(eg._charts) == 2   # histograms of the raw and the curved grade
    cached = openpyxl.load_workbook(io.BytesIO(data), data_only=True)["Exported Grades"]
    # Ann: 90 + 10/2 = 95 -> A ; Bob: 70.5 + 4 = 74.5 -> C
    assert [cached.cell(row=r, column=len(hdr)).value for r in (2, 3)] == ["A", "C"]


@pytest.mark.skipif(shutil.which("soffice") is None or not SAMPLE.exists(),
                    reason="needs LibreOffice and the (uncommitted) sample export")
def test_curve_and_letters_recalculate_after_editing_the_inputs(tmp_path):
    """Change the curve and a cutoff in the workbook, let LibreOffice recalculate, compare with Python."""
    ds = ge.build_dataset(ge.load_gradescope(SAMPLE.read_bytes()))
    res, data = build(ds, ge.PRESET_ECE50024, decimals=2, sort_by="Final_Grade",
                      srcs=[{"name": SAMPLE.name, "data": SAMPLE.read_bytes(), "label": "Gradescope"}])
    wb = openpyxl.load_workbook(io.BytesIO(data))
    eg = wb["Exported Grades"]
    p = _panel(eg)
    val = lambda label: eg.cell(row=p[label].row, column=p[label].column + 1)  # noqa: E731
    val("Exponent").value = 0.9
    # move the B cutoff from 83 to 81 and add a new "B*" row in a spare line at 82
    b_row = [c for c in eg.iter_rows() for c in c if c.value == "B" and c.column == p["Letter"].column][0].row
    eg.cell(row=b_row, column=p["Letter"].column + 1).value = 81
    spare = p["Letter"].row + 1 + len(xr.DEFAULT_SCALE)
    eg.cell(row=spare, column=p["Letter"].column).value = "B*"
    eg.cell(row=spare, column=p["Letter"].column + 1).value = 82.5
    eg.cell(row=spare, column=p["Letter"].column + 2).value = 3.1
    path = tmp_path / "edited.xlsx"
    wb.save(path)
    out = _recalc(path.read_bytes(), tmp_path)["Exported Grades"]
    scale = [(lt, (81 if lt == "B" else m), g) for lt, m, g in xr.DEFAULT_SCALE] + [("B*", 82.5, 3.1)]
    final = ge._round_half_up(res.values["Final_Grade"], 2)
    exp_curved = xr.power_curve(final, 0.9, 100, 2)
    hdr = table_header(out)
    got_c = [out.cell(row=r + 2, column=len(hdr) - 1).value for r in range(len(final))]
    got_l = [out.cell(row=r + 2, column=len(hdr)).value for r in range(len(final))]
    assert got_c == pytest.approx(list(exp_curved))
    exp_l = [xr.letter_for(v, scale)[0] for v in exp_curved]
    assert got_l == exp_l
    p2 = _panel(out)
    gpa = out.cell(row=p2["Average GPA"].row, column=p2["Average GPA"].column + 1).value
    assert gpa == pytest.approx(np.mean([xr.letter_for(v, scale)[2] for v in exp_curved]))
    # stats of the curved grade follow the curve; stats of the raw grade don't
    cur = p2["Stats of Curved Grade"]
    assert out.cell(row=cur.row + 1, column=cur.column + 1).value == pytest.approx(exp_curved.mean())
    raw = p2["Stats of Final_Grade"]
    assert out.cell(row=raw.row + 1, column=raw.column + 1).value == pytest.approx(final.mean())
    assert sum(_hist_counts(out, cur)) == len(final) and sum(_hist_counts(out, raw)) == len(final)
    counts = {out.cell(row=r, column=p2["Letter"].column).value: out.cell(row=r, column=p2["Letter"].column + 3).value
              for r in range(p2["Letter"].row + 1, p2["Letter"].row + 1 + len(xr.DEFAULT_SCALE) + 1)}
    assert sum(v for v in counts.values() if isinstance(v, (int, float))) == len(final)
    assert counts["B*"] == exp_l.count("B*")
