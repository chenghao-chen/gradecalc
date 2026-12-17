"""Tests for grade_engine. Run with:  python -m pytest tests"""
import io

import numpy as np
import pandas as pd
import pytest

import grade_engine as ge

GS = b"""First Name,Last Name,SID,Email,Exam 1,Exam 1 - Max Points,Exam 1 - Submission Time,Exam 1 - Lateness (H:M:S),Quiz 1,Quiz 1 - Max Points,Quiz 1 - Submission Time,Quiz 1 - Lateness (H:M:S),Quiz 2,Quiz 2 - Max Points,Quiz 2 - Submission Time,Quiz 2 - Lateness (H:M:S),Day One,Day One - Max Points,Day One - Submission Time,Day One - Lateness (H:M:S),Total Lateness (H:M:S)
Ann,Lee,012345678,ANN@example.edu ,90,100,,00:00:00,10,10,,00:00:00,,10,,00:00:00,,6,,00:00:00,00:00:00
Bob,Kim,000000123,bob@example.edu,70.5,100,,00:00:00,8,10,,05:00:00,9,10,,00:00:00,,6,,00:00:00,05:00:00
"""

IC = b"""Student Name,Student ID,Email,Session 1,Session 2,Total
Possible Points,,,2,2,4
"Lee, Ann",S1,ann@example.edu,2,1,3
"Doe, Cat",S3,cat@example.edu,2,2,4
"""


def dataset(ic=False):
    gs = ge.load_gradescope(GS)
    if ic:
        icd, possible = ge.load_iclicker(IC)
        return ge.build_dataset(gs, icd, possible)
    return ge.build_dataset(gs)


def run(formula, ds=None):
    ds = ds or dataset()
    return ge.run_formula(formula, ge.formula_inputs(ds), len(ds.students))


# ---------- loading ----------
def test_sid_keeps_leading_zeros():
    ds = dataset()
    assert ds.students["SID"].tolist() == ["012345678", "000000123"]


def test_email_normalized_and_items_detected():
    ds = dataset()
    assert ds.students["Email"].tolist() == ["ann@example.edu", "bob@example.edu"]
    assert list(ds.items) == ["Exam_1", "Quiz_1", "Quiz_2", "Day_One"]
    assert ds.items["Exam_1"].max_points == 100
    assert ds.late["Quiz_1"].tolist() == [False, True]


def test_item_summary_flags():
    s = ge.item_summary(dataset()).set_index("Variable")
    assert s.loc["Day_One", "Check"] == "No scores at all"
    assert s.loc["Quiz_2", "Blank"] == 1
    assert s.loc["Quiz_1", "Late"] == 1


def test_iclicker_merge():
    ds = dataset(ic=True)
    assert ds.students["Email"].tolist() == ["ann@example.edu", "bob@example.edu", "cat@example.edu"]
    assert ds.items["Session_1"].max_points == 2 and ds.items["Total"].max_points == 4
    assert ds.scores["Total"].tolist()[0] == 3 and np.isnan(ds.scores["Total"].tolist()[1])
    assert any("Gradescope but not iClicker" in n for n in ds.notes)
    assert any("iClicker but not Gradescope" in n for n in ds.notes)
    assert ds.students.loc[2, "First Name"] == "Doe, Cat"  # filled from iClicker


def test_name_collision_between_files():
    ic = IC.replace(b"Session 1", b"Exam 1")
    gs = ge.load_gradescope(GS)
    icd, p = ge.load_iclicker(ic)
    ds = ge.build_dataset(gs, icd, p)
    assert "Exam_1" in ds.items and "Exam_1_iclicker" in ds.items
    assert ds.items["Exam_1"].source == "Gradescope"


def test_missing_email_column():
    with pytest.raises(ValueError):
        ge.load_gradescope(b"Name,Score\nA,1\n")


def test_clean_var_name():
    assert ge.clean_var_name("Quiz for Lecture 27 Matching Techniques") == "Quiz_for_Lecture_27_Matching_Techniques"
    assert ge.clean_var_name("Second Submission \u2013 Code") == "Second_Submission_Code"
    assert ge.clean_var_name("100% Bonus") == "var_100pct_Bonus"
    assert ge.clean_var_name("class") == "class_"
    assert ge.clean_var_name("max") == "max_"


# ---------- formulas ----------
def test_basic_weights_and_blank_is_zero():
    r = run("Final = 0.5 * Exam_1 + 5 * (Quiz_1 + Quiz_2)")
    assert r.values["Final"].tolist() == pytest.approx([45 + 50, 35.25 + 85])


def test_drop_lowest_and_scalar_variable():
    r = run("K = 1\nQ = drop_lowest(K, Quiz_1, Quiz_2)")
    assert r.values["K"] == 1
    assert r.values["Q"].tolist() == [10, 9]


def test_drop_lowest_rejects_bad_k():
    for k in ("2", "-1", "0.5", "Exam_1"):
        with pytest.raises(ge.FormulaError):
            run(f"Q = drop_lowest({k}, Quiz_1, Quiz_2)")


def test_functions():
    r = run(
        "a = max(Exam_1, 80)\nb = min(Quiz_1, Quiz_2)\nc = sum(Quiz_1, Quiz_2, 1)\nd = mean(Quiz_1, Quiz_2)\n"
        "e = round(Exam_1 / 3, 1)\nf = clip(Exam_1, 0, 75)\ng = where(Exam_1 >= 80, 1, 0)\n"
        "h = Exam_1 / class_max(Exam_1) * 100\ni = where((Exam_1 > 50) & (Quiz_1 > 9), 1, 0)\n"
        "j = abs(-Exam_1) + floor(0.5) + ceil(0.2)\nk = -Quiz_1"
    )
    v = r.values
    assert v["a"].tolist() == [90, 80]
    assert v["b"].tolist() == [0, 8]
    assert v["c"].tolist() == [11, 18]
    assert v["d"].tolist() == [5, 8.5]
    assert v["e"].tolist() == [30.0, 23.5]
    assert v["f"].tolist() == [75, 70.5]
    assert v["g"].tolist() == [1, 0]
    assert v["h"].tolist() == pytest.approx([100, 78.333333])
    assert v["i"].tolist() == [1, 0]
    assert v["j"].tolist() == [91, 71.5]
    assert v["k"].tolist() == [-10, -8]


def test_round_half_up_handles_float_noise():
    assert ge._round_half_up(np.array([84.45, 89.5, 2.675, 86.14999999999999, -0.5]), 1).tolist() == \
        [84.5, 89.5, 2.7, 86.2, -0.5]
    assert ge._round_half_up(np.array([-2.5, -0.45]), 0).tolist() == [-3, -0]
    assert ge._round_half_up(np.array([89.5, 0.5, 1.5]), 0).tolist() == [90, 1, 2]


def test_multiline_backslash_with_trailing_space_and_brackets():
    r = run("Q = drop_lowest(0, \\   \n    Quiz_1, \\ \n Quiz_2 \\\n)\nT = (Exam_1 +\n     Quiz_1)")
    assert r.values["Q"].tolist() == [10, 17]
    assert r.values["T"].tolist() == [100, 78.5]


def test_comments_and_blank_lines():
    r = run("# header\n\nA = Exam_1  # trailing comment\n")
    assert list(r.values) == ["A"]


def test_export_order_and_uploaded_columns():
    ds = dataset()
    r = run("A = Exam_1 * 2\nB = 1\nexport(Quiz_2, A)", ds)
    out = ge.build_results(ds, r)
    assert list(out.columns) == ["First Name", "Last Name", "SID", "Email", "Quiz_2", "A"]
    assert out["Quiz_2"].tolist() == [0, 9]  # uploaded column; blank counts as 0


def test_default_export_skips_single_numbers():
    ds = dataset()
    out = ge.build_results(ds, run("K = 3\nA = Exam_1 + K", ds))
    assert "K" not in out.columns and out["A"].tolist() == [93, 73.5]


def test_reassignment_keeps_last_value_and_order():
    r = run("A = 1\nB = Exam_1\nA = B * 2")
    assert list(r.values) == ["B", "A"]
    assert r.values["A"].tolist() == [180, 141]


@pytest.mark.parametrize("formula, fragment", [
    ("A = Exam1", "Did you mean `Exam_1`"),
    ("A = maxx(Exam_1, 1)", "Did you mean `max`"),
    ("A = Exam_1 +", "Line 1"),
    ("A = drop_lowest(0, \\ Quiz_1)", "a \\ must be the very last character"),
    ("A = (Exam_1", "never closed"),
    ("Exam_1 + 1", "doesn't save its result"),
    ("A, B = 1, 2", "one name on the left"),
    ("max = 3", "built-in function"),
    ("A = Exam_1.real", "isn't supported"),
    ("A = __import__('os')", "Unknown function"),
    ("A = 'text'", "Only numbers"),
    ("A = Exam_1 if Quiz_1 else 0", "where(condition"),
    ("A = Exam_1 and Quiz_1", "& and |"),
    ("import os", "Only `Name = formula`"),
    ("export(Missing)", "Unknown variable `Missing`"),
    ("A = round(Exam_1, digits=1)", "named arguments"),
    ("A = round()", "Wrong number"),
    ("A = sum()", "at least one"),
    ("A = 1 + export(Exam_1)", "own line"),
    ("A = max", "is a function"),
])
def test_errors_are_friendly(formula, fragment):
    with pytest.raises(ge.FormulaError) as e:
        run(formula)
    assert fragment in str(e.value)


def test_error_reports_correct_line():
    with pytest.raises(ge.FormulaError) as e:
        run("A = Exam_1\n\n# c\nB = Nope")
    assert e.value.line == 4


def test_warnings():
    r = run("Exam_1 = Exam_1 * 2\nZ = Exam_1 / (Quiz_2 - Quiz_2)\nC = 5\nexport(Z, C)")
    joined = " ".join(r.warnings)
    assert "replaces the uploaded column" in joined
    assert "not a number for 2 student" in joined
    assert "single number" in joined


def test_preset_used_only_when_columns_match():
    ds = dataset()
    assert ge.preset_name(ds) == "generic"
    assert "ECE 50024" not in ge.starter_formula(ds)
    needs = ge.formula_needs(ge.PRESET_ECE50024)
    assert "Exam_1" in needs and "Quiz_for_Lecture_36" in needs and "DROP" not in needs and "drop_lowest" not in needs
    assert len([n for n in needs if n.startswith("Quiz_for_Lecture_")]) == 36


def test_starter_formula_runs_on_its_own_data():
    ds = dataset(ic=True)
    text = ge.starter_formula(ds)
    r = run(text, ds)
    assert "Final_Grade" in r.values and np.all(np.isfinite(r.values["Final_Grade"]))


def test_excel_keeps_sid_as_text():
    ds = dataset()
    out = ge.build_results(ds, run("A = Exam_1", ds))
    back = pd.read_excel(io.BytesIO(ge.to_excel(out)), dtype={"SID": str})
    assert back["SID"].tolist() == ["012345678", "000000123"]
    import openpyxl
    wb = openpyxl.load_workbook(io.BytesIO(ge.to_excel(out)))
    assert wb.active["C2"].data_type == "s"


def test_histogram():
    h = ge.histogram(np.array([61.0, 64.9, 65.0, 99.0, np.nan]))
    assert h.loc["60–65", "Students"] == 2 and h.loc["65–70", "Students"] == 1
    assert h["Students"].sum() == 4
    assert list(h.index)[-1] == "95–100"
    h2 = ge.histogram(np.array([90.0, 100.0]))
    assert list(h2.index) == ["90–95", "95–100"] and h2["Students"].tolist() == [1, 1]
    assert ge.histogram(np.array([70.0]))["Students"].tolist() == [1]


# ---------- show the work ----------
def test_drop_lowest_records_which_items_were_dropped():
    r = run("Q = drop_lowest(1, Quiz_1, Quiz_2)\nT = Q + 1")
    (d,) = r.drops
    assert d["target"] == "Q" and d["k"] == 1 and d["labels"] == ["Quiz_1", "Quiz_2"]
    assert d["dropped"] == [["Quiz_2"], ["Quiz_1"]]  # Ann's blank Quiz 2 (0) and Bob's 8
    assert r.lines == {"Q": 1, "T": 2}
    assert r.inputs_used == ["Quiz_1", "Quiz_2"]


def test_student_breakdown_fills_in_numbers():
    ds = dataset()
    r = run("K = 1\nQ = drop_lowest(K, Quiz_1, Quiz_2)\nP = Quiz_1 + Quiz_2 - 0.5 * Q\nN = -Exam_1 + max(Q, 3)", ds)
    ann = ge.student_breakdown(ds, r, 0)
    assert [b["name"] for b in ann] == ["K", "Q", "P", "N"]
    assert ann[1]["formula"] == "drop_lowest(K, Quiz_1, Quiz_2)"
    assert ann[1]["worked"] == "drop_lowest(1, 10, 0)" and ann[1]["value"] == 10
    assert ann[1]["dropped"] == [["Quiz_2"]] and ann[1]["drop_counts"] == [(1, 2)]
    assert ann[1]["blank_inputs"] == ["Quiz_2"]
    assert ann[2]["worked"] == "10 + 0 - 0.5 * 10" and ann[2]["value"] == 5
    assert ann[3]["worked"] == "-90 + max(10, 3)" and ann[3]["value"] == -80
    bob = ge.student_breakdown(ds, r, 1)
    assert bob[2]["worked"] == "8 + 9 - 0.5 * 9" and bob[2]["blank_inputs"] == []


def test_real_export_matches_independent_calculation():
    """On a real Gradescope export (kept locally, never committed): the engine agrees with a plain pandas
    calculation of the ECE 50024 rules (drop 6 + bonus), and the preset gives the same grades."""
    import pathlib
    path = pathlib.Path(__file__).with_name("ece50024_sample.csv")
    if not path.exists():
        pytest.skip("sample export not present (student data is not committed)")
    raw = pd.read_csv(path, dtype={"SID": str})
    ds = ge.build_dataset(ge.load_gradescope(path.read_bytes()))
    quizzes = sorted((v for v in ds.items if v.startswith("Quiz_for_Lecture_")),
                     key=lambda v: int(v.split("_")[3]))
    formula = (
        "Q = drop_lowest(6, " + ", ".join(quizzes) + ")\n"
        "Quiz_Pct = Q * 100 / (10 * 30)\n"
        "Project = First_Submission + Second_Submission_Report + Final_Submission_A_Main_Research_Paper"
        " + Final_Submission_B_LLM_Reflection_Report\n"
        "Final = 0.2*Exam_1 + 0.2*Exam_2 + 0.2*Exam_3 + 0.2*Quiz_Pct + 0.2*Project + Course_Evaluation_Bonus\n"
    )
    r = ge.run_formula(formula, ge.formula_inputs(ds), len(ds.students))

    # Independent calculation straight from the CSV with pandas.
    qcols = [c for c in raw.columns if c.startswith("Quiz for Lecture") and " - " not in c]
    kept = np.sort(raw[qcols].fillna(0).to_numpy(), axis=1)[:, 6:].sum(axis=1)
    project = raw[["First Submission", "Second Submission - Report", "Final Submission A (Main): Research Paper",
                   "Final Submission B (LLM): Reflection Report"]].fillna(0).sum(axis=1)
    expected = (0.2 * (raw["Exam 1"] + raw["Exam 2"] + raw["Exam 3"] + kept * 100 / 300 + project)
                + raw["Course Evaluation Bonus"].fillna(0))
    assert len(qcols) == 36 and np.allclose(r.values["Final"], expected.to_numpy())
    assert ds.students["SID"].tolist() == raw["SID"].tolist()          # leading zeros kept
    # every dropped quiz is one of that student's lowest scores
    for row, dropped in enumerate(r.drops[0]["dropped"]):
        scores = raw.loc[row, qcols].fillna(0).to_numpy()
        names = [ge.clean_var_name(c) for c in qcols]
        got = sorted(scores[names.index(d)] for d in dropped)
        assert got == sorted(scores)[:6]

    # The built-in ECE 50024 preset is chosen for this export and gives the same grades.
    assert ge.preset_name(ds) == "ECE 50024" and ge.starter_formula(ds) == ge.PRESET_ECE50024
    p = ge.run_formula(ge.PRESET_ECE50024, ge.formula_inputs(ds), len(ds.students))
    assert np.allclose(p.values["Final_Grade"], r.values["Final"])
    assert p.export[-1] == "Final_Grade" and not p.warnings


# ---------- hostile and unusual input ----------
def test_csv_download_neutralises_formula_text():
    df = pd.DataFrame({"First Name": ['=HYPERLINK("http://x","y")', "+1", "-2", "@SUM(A1)", "Ann"],
                       "SID": ["012", "013", "014", "015", "016"], "Final": [90.0, -5.0, 3.0, 4.0, 5.0]})
    text = ge.to_csv_bytes(df).decode("utf-8-sig").splitlines()
    assert text[1].startswith('"\'=HYPERLINK') and text[2].startswith("'+1") and text[3].startswith("'-2")
    assert text[4].startswith("'@SUM") and text[5].startswith("Ann") and text[2].endswith(",-5.0")


@pytest.mark.parametrize("formula", [
    "F = __import__('os').system('echo hi')", "F = (lambda: 1)()", "F = [x for x in Exam_1]",
    "F = Exam_1.__class__", "F = " + "(" * 400 + "Exam_1" + ")" * 400, "F = " + "(" * 5000 + "1" + ")" * 5000,
    "F = open", "F = Exam_1[0]", "F = 'a' * 10", "F = round(Exam_1, 400)", "F = round(Exam_1, 1.5)",
    "F = drop_lowest(10**18, Quiz_1, Quiz_2)", "F = clip(Exam_1)", "F = where(Exam_1)",
    "F = " + " + ".join(["Exam_1"] * 20000), "import os", "F = Exam_1 if 1 else 2", "del Exam_1",
    "F = {1: 2}", "F = Exam_1 @ Exam_1", "F: int = 3", "F += 1", "for i in Exam_1: pass",
])
def test_hostile_or_broken_formulas_give_a_message_not_a_crash(formula):
    with pytest.raises(ge.FormulaError):
        run(formula)


def test_overflow_and_division_by_zero_are_warned_not_crashed():
    r = run("A = 10 ** 400\nB = Exam_1 / 0\nC = Exam_1 ** 99999")
    joined = " ".join(r.warnings)
    assert "`A` is not a number" in joined and "`B` is not a number" in joined and "`C` is not a number" in joined


def test_long_but_reasonable_formula_works():
    r = run("F = " + " + ".join(["Quiz_1"] * 100))
    assert r.values["F"].tolist() == [1000, 800]


def test_unusual_uploads():
    def gs(rows):
        head = "First Name,Last Name,SID,Email,Exam 1,Exam 1 - Max Points"
        return (head + "\n" + "\n".join(rows) + "\n").encode()
    # no students
    ds = ge.build_dataset(ge.load_gradescope(gs([])))
    assert len(ds.students) == 0 and ge.run_formula("F = Exam_1", ge.formula_inputs(ds), 0).values["F"].size == 0
    # duplicate emails differing in case and spaces: first row kept, and noted
    ds = ge.build_dataset(ge.load_gradescope(gs(["A,B,0123,a@x.edu,90,100", "C,D,0999, A@X.EDU ,50,100"])))
    assert len(ds.students) == 1 and ds.scores["Exam_1"].tolist() == [90] and any("more than once" in n for n in ds.notes)
    # text in a score column, percentages, thousands separators
    ds = ge.build_dataset(ge.load_gradescope(gs(['A,B,1,a@x.edu,EX,100', 'C,D,2,c@x.edu,85%,100',
                                                 'E,F,3,e@x.edu,"1,000",100'])))
    assert np.isnan(ds.scores["Exam_1"].iloc[0]) and ds.scores["Exam_1"].tolist()[1:] == [85, 1000]
    # rows without an email are ignored; unicode names survive
    ds = ge.build_dataset(ge.load_gradescope(gs(["Zoë,Ñúñez,1,z@x.edu,70,100", "No,Email,2,,60,100"])))
    assert ds.students["First Name"].tolist() == ["Zoë"]


def test_floor_ceil_ignore_float_noise():
    # 0.1 * 3 * 100 is stored as 30.000000000000004 and 0.29 * 100 as 28.999999999999996
    r = run("A = ceil(0.1 * 3 * 100)\nB = floor(0.29 * 100)\nC = (0.29 * 100) // 1")
    assert float(np.atleast_1d(r.values["A"])[0]) == 30
    assert float(np.atleast_1d(r.values["B"])[0]) == 29 and float(np.atleast_1d(r.values["C"])[0]) == 29
