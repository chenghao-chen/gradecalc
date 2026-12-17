# 🎓 Grade Calculator

A grading tool for TAs and instructors. It merges Gradescope and iClicker exports, applies your grading formula, and exports an Excel report that shows how every grade was calculated.

**Privacy:** the app runs entirely on the user's own computer, either inside the browser tab (web version) or as a local program (desktop version). Uploaded grade files are never sent to any server, and this repository contains no student data.

## Use it

### On the web (nothing to install)

Open the GitHub Pages site for this repository, for example `https://<your-github-username>.github.io/gradecalc/`. The first visit takes about 30 seconds while Python and pandas download into the browser; later visits are faster. It works in current Chrome, Edge, Firefox and Safari, on Windows, Mac and Chromebooks.

The page is the same `app.py` running in the browser through [stlite](https://github.com/whitphx/stlite) (Pyodide). GitHub Pages only serves the code; your files stay in your browser tab.

**To turn the site on (once):** on GitHub, go to **Settings → Pages**, set **Source** to *Deploy from a branch*, choose branch `main` and folder `/ (root)`, and save. The site updates on every push.

### As a desktop app

* **Windows:** double-click `GradeCalculator.exe`.
* **Mac:** double-click `GradeCalculator`. If macOS says it's from an unidentified developer, right-click it and choose **Open** once.

A small terminal window opens and your browser shows the app. Keep the window open while you use it, and close it to quit.

## How to use it

1. **Upload** the Gradescope CSV (Assignments → Download Grades → Download CSV), and the iClicker CSV if you use one. Students are matched by email.
2. **Check the data.** The app flags items with no scores at all, blank scores, late submissions, items worth 0 points, and students who appear in only one file.
3. **Write the formula.** The editor starts with a preset (the ECE 50024 formula when the upload has its columns, otherwise a starter built from your columns). **Save formula** and **Load formula** let you reuse one.
4. **Calculate**, review, and download the Excel report.

### Formula rules

* One `Name = ...` per line. `#` starts a comment.
* Blank scores count as **0**.
* A line continues inside brackets, or after a `\` at its very end.
* `export(a, b, ...)` chooses which columns go on Exported Grades, in order. Without it, every computed column is exported.

| Function | What it does |
| --- | --- |
| `max(a, b, ...)`, `min(...)`, `sum(...)`, `mean(...)` | Per student, across the items given |
| `drop_lowest(k, a, b, ...)` | Drops each student's `k` lowest items and returns the total of the rest |
| `round(x, digits)` | Rounds; `.5` rounds up (89.5 → 90), like Excel |
| `abs(x)`, `floor(x)`, `ceil(x)`, `clip(x, low, high)` | The usual |
| `where(condition, a, b)` | `a` where the condition holds, else `b`; combine conditions with `&` and `\|` |
| `class_mean(x)`, `class_max(x)` | One number for the whole class (for curving) |

Example:

```python
DROP = 6
Quiz_Pct = drop_lowest(DROP, Quiz_1, Quiz_2, Quiz_3, Quiz_4, Quiz_5, Quiz_6, Quiz_7, Quiz_8) * 100 / (10 * (8 - DROP))
Final_Grade = 0.3*Exam_1 + 0.3*Exam_2 + 0.4*Quiz_Pct + Course_Evaluation_Bonus
export(Quiz_Pct, Final_Grade)
```

## The Excel report

The sheets, left to right:

1. **Exported Grades**: the app's results (the `export(...)` columns) as fixed values, rounded, in the same order as the uploaded file, with filter buttons for sorting. It ends with two formula columns, **Curved Grade** and **Letter Grade**. To the right, top to bottom: stats of the raw grade (average, median, lowest, highest, students) with an Excel histogram; the power curve, *Curved Grade = Full score × (Final_Grade ÷ Full score) ^ Exponent* (it starts at exponent 1, i.e. no change; below 1 raises grades), next to the letter scale (letter, minimum score, grade points, starting with Purdue's grade points, with spare rows, plus the count and share of each letter); then stats of the curved grade with its histogram, and the average GPA. Editable cells are light blue. Change any light blue cell and everything updates.
2. **One sheet per formula line**, calculated entirely by cell reference and named after the variable (e.g. `Quiz_Kept`, `Quiz_Pct`, `Project`, `Final_Grade`). Each sheet shows the line at the top, then a table: the student, every value the line uses, and the result. For example, `Project` lists First Submission, Second Submission, Paper and Reflection next to `=D3+E3+F3+G3`. Uploaded scores link to the uploaded-file sheet (blue headers); results of earlier lines link to their sheet (green headers). Values shown in grey italics were blank in the upload and count as 0. `drop_lowest` sheets also list which items were dropped.
3. **The uploaded files, unchanged**, each on a sheet named after the file. SIDs keep their leading zeros.
4. **Settings & log**: single-number settings such as `DROP` (change one and the workbook recalculates), then the app version, the time, each uploaded file's SHA-256 fingerprint, the rules, the functions used, any warnings, and the formula with line numbers.

Each formula cell also stores the app's value, so previewers that don't recalculate still show the right numbers. A formula piece with no Excel equivalent (for example `drop_lowest` with the same item listed twice) is written as plain numbers and listed in the log.

## Building the desktop app

Builds need Python 3.10–3.13. Each build runs the tests first and stops if any fail.

* **Windows:** double-click `build_exe.bat` → `dist\GradeCalculator.exe`
* **Mac:** double-click `build_mac.command` → `dist/GradeCalculator`. If macOS won't run it, run `chmod +x build_mac.command` once in Terminal.
* **Both, on GitHub:** **Actions → Build apps → Run workflow**, then download the results from the run's *Artifacts*.

The result is one self-contained file (Python and every package included) that you can send to someone; nothing else needs installing. The Windows .exe runs on 64-bit Windows 10/11; a Mac build runs on Macs with the same chip type as the one that built it. Unsigned apps trigger a SmartScreen or Gatekeeper warning the first time.

## Development

```bash
pip install -r requirements.txt
streamlit run app.py        # or: python run_app.py
python -m pytest tests      # requires pytest; the Excel recalculation tests also need LibreOffice
```

* `app.py`: the Streamlit interface (the same file runs on the web page and in the desktop app).
* `grade_engine.py`: loading, merging and the formula engine (no Streamlit). Formulas are parsed and checked, never run as Python, so a formula can only do arithmetic with the listed functions.
* `excel_report.py`: the Excel report with live formulas.
* `index.html`: the web page (stlite).
* `tests/`: automated tests. Tests that need a real export look for `tests/ece50024_sample.csv`, which is ignored by git and must never be committed.
* `run_app.py`, `gradecalc.spec`, `build_exe.bat`, `build_mac.command`, `.github/workflows/build.yml`: packaging.

**Never commit student data.** `.gitignore` excludes `*.csv`, `*.xlsx` and `*.xls`; keep real exports outside the repository or in `tests/` under the ignored name.

---

By Ryan Chen
