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
    assert head[6] == "A (line 13)" and ws.cell(row=first, column=8).value.startswith(f"=SUM(D{first}:F{first})-SUMPRODUCT(SMALL(")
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
    # summary and distribution to the right, as formulas over the A column, plus a chart
    sc = len(hdr) + 1
    col = xr.xl_col_to_name(hdr.index("A"))
    assert eg.cell(row=1, column=sc + 1).value == "Summary of A"
    assert eg.cell(row=2, column=sc + 2).value == f"=AVERAGE(${col}$2:${col}$3)"
    assert eg.cell(row=9, column=sc + 1).value == "Score range"
    assert eg.cell(row=10, column=sc + 2).value.startswith(f'=COUNTIFS(${col}$2:${col}$3,">="&')
    assert len(eg._charts) == 1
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
    # the summary next to Exported Grades is recalculated from the table's own values
    eg = wb["Exported Grades"]
    hdr = table_header(eg)
    sc = len(hdr) + 1
    final = ge._round_half_up(res.values["Final_Grade"], 2)
    assert eg.cell(row=2, column=sc + 2).value == pytest.approx(final.mean())
    assert eg.cell(row=3, column=sc + 2).value == pytest.approx(np.median(final))
    assert eg.cell(row=6, column=sc + 2).value == len(final)
    counts = [eg.cell(row=10 + i, column=sc + 2).value for i in range(len(ge.histogram(final)))]
    assert counts == ge.histogram(final)["Students"].tolist() and sum(counts) == len(final)
    assert openpyxl.load_workbook(io.BytesIO(data)).defined_names["DROP"] is not None
