import hashlib
import sys
from datetime import datetime

import numpy as np
import pandas as pd
import streamlit as st

import excel_report
import grade_engine as ge

try:
    from streamlit_ace import st_ace
    HAS_ACE = True
except ImportError:  # the plain editor still works without the package
    HAS_ACE = False

# True when running as a web page (stlite / Pyodide): Python runs inside the browser tab.
IN_BROWSER = sys.platform == "emscripten"


def now_text() -> str:
    if IN_BROWSER:
        from js import Date  # the browser's clock and time zone
        return str(Date.new().toLocaleString())
    return datetime.now().strftime("%Y-%m-%d %H:%M")


st.set_page_config(page_title="Grade Calculator", page_icon="🎓", layout="wide")

# ==========================================
# STATE
# ==========================================
DEFAULTS = {
    "formula": "",          # the formula text (source of truth for both editors)
    "editor_version": 0,    # bumped when the formula is replaced, so the editor reloads it
    "result": None,         # last successful calculation
    "error": None,          # last formula error
    "data_sig": None,       # which uploads the formula/result belong to
}
for k, v in DEFAULTS.items():
    st.session_state.setdefault(k, v)


def footer():
    st.divider()
    where = "inside this browser tab" if IN_BROWSER else "on this computer"
    st.caption(f"Grade Calculator · by Ryan Chen  \n🔒 Your files never leave your computer: everything runs {where}, "
               "and nothing you upload is sent to any server.")


def finish():
    """End the page here, keeping the authorship line at the bottom."""
    footer()
    st.stop()


def set_formula(text: str):
    st.session_state.formula = text
    st.session_state.editor_version += 1


@st.cache_data(show_spinner=False)
def load_data(gs_bytes: bytes, ic_bytes: bytes | None):
    gs = ge.load_gradescope(gs_bytes)
    ic, possible = ge.load_iclicker(ic_bytes) if ic_bytes else (None, None)
    return ge.build_dataset(gs, ic, possible)


# ==========================================
# SIDEBAR: quick guide + function reference
# ==========================================
with st.sidebar:
    st.header("How it works")
    st.markdown(
        "1. **Upload** your Gradescope CSV (and iClicker CSV, if you use it).\n"
        "2. **Check** the data warnings.\n"
        "3. **Write** the grading formula: one `Name = ...` per line.\n"
        "4. **Calculate**, review, and download.\n\n"
        + ("Everything runs inside this browser tab; uploaded files never leave your computer."
           if IN_BROWSER else "Everything runs on this computer; no student data leaves it.")
    )
    st.subheader("Rules")
    st.markdown(
        "- Blank scores count as **0**.\n"
        "- Use `+ - * / **`, brackets, and comparisons (`>`, `>=`, `==`).\n"
        "- A line continues inside brackets, or after a `\\` at its very end.\n"
        "- `#` starts a comment.\n"
        "- The **Functions** tab next to the editor lists every function."
    )
    st.divider()
    if st.button("Start over", width="stretch"):
        for k in list(st.session_state.keys()):
            del st.session_state[k]
        st.cache_data.clear()
        st.rerun()

st.title("🎓 Grade Calculator")
st.caption("Merge Gradescope and iClicker exports, apply your grading formula, and export the final roster.")

# ==========================================
# STEP 1: UPLOAD
# ==========================================
st.header("1 · Upload")
c1, c2 = st.columns(2)
with c1:
    gs_file = st.file_uploader("Gradescope CSV (required)", type=["csv"], key="gs_upload")
with c2:
    ic_file = st.file_uploader("iClicker CSV (optional)", type=["csv"], key="ic_upload")

if not gs_file:
    st.info("Upload a Gradescope export to begin. In Gradescope: **Assignments → Download Grades → Download CSV**.")
    finish()

gs_bytes = gs_file.getvalue()
ic_bytes = ic_file.getvalue() if ic_file else None
try:
    ds = load_data(gs_bytes, ic_bytes)
except Exception as e:  # unreadable or unexpected file
    st.error(f"Couldn't read the upload: {e}")
    finish()

data_sig = hashlib.sha1(gs_bytes + b"|" + (ic_bytes or b"")).hexdigest()
if st.session_state.data_sig != data_sig:
    # New data: old results no longer apply. Keep the user's formula if they wrote one.
    st.session_state.data_sig = data_sig
    st.session_state.result = None
    st.session_state.error = None
    if not st.session_state.formula.strip():
        set_formula(ge.starter_formula(ds))

n_students = len(ds.students)
summary = ge.item_summary(ds)
m1, m2, m3 = st.columns(3)
m1.metric("Students", n_students)
m2.metric("Grade items", len(ds.items))
m3.metric("Items to check", int((summary["Check"] != "").sum()) if len(summary) else 0)

# ==========================================
# STEP 2: CHECK DATA
# ==========================================
st.header("2 · Check the data")
for note in ds.notes:
    st.warning(note)
if len(summary):
    empty = summary.loc[summary["Blank"] == n_students, "Variable"].tolist()
    if empty:
        st.warning("**No scores at all** (everyone would get 0 if you use these): "
                   + ", ".join(f"`{v}`" for v in empty))
    partly = summary[(summary["Blank"] > 0) & (summary["Blank"] < n_students)]
    if len(partly):
        st.info(f"{len(partly)} item(s) have some blank scores, which count as 0. "
                "Excused work should be handled in the formula or entered in Gradescope.")
    late = summary[summary["Late"] > 0]
    if len(late):
        st.info(f"{len(late)} item(s) have late submissions. Late work counts at full credit unless "
                "your formula or Gradescope applies a penalty.")
    if "SID" in ds.students.columns:
        st.caption("SIDs are kept as text, so leading zeros (e.g. 012345678) are preserved.")

    with st.expander("All grade items", expanded=False):
        query = st.text_input("Filter", placeholder="Type part of a name, e.g. quiz", key="item_filter")
        shown = summary
        if query:
            mask = summary["Variable"].str.contains(query, case=False) | summary["Column"].str.contains(query, case=False)
            shown = summary[mask]
        st.dataframe(
            shown, hide_index=True, width="stretch",
            column_config={
                "Variable": st.column_config.TextColumn("Formula name", help="Use this name in your formula"),
                "Column": st.column_config.TextColumn("Original column"),
                "Max points": st.column_config.NumberColumn(format="%g"),
                "Average": st.column_config.NumberColumn(format="%.2f"),
            },
        )

# ==========================================
# STEP 3: FORMULA
# ==========================================
st.header("3 · Grading formula")

tools = st.columns([1, 1, 1, 2])
with tools[0]:
    preset_help = ("Replace the editor contents with the ECE 50024 grading formula"
                   if ge.preset_name(ds) == "ECE 50024"
                   else "Replace the editor contents with a template built from your columns")
    if st.button("Insert preset formula", width="stretch", help=preset_help):
        set_formula(ge.starter_formula(ds))
        st.rerun()
with tools[1]:
    st.download_button("Save formula (.txt)", data=st.session_state.formula.encode("utf-8"),
                       file_name="grading_formula.txt", mime="text/plain", width="stretch")
with tools[2]:
    with st.popover("Load formula", width="stretch"):
        loaded = st.file_uploader("Formula file", type=["txt", "py"], key="formula_upload",
                                  label_visibility="collapsed")
        if loaded is not None and st.button("Use this file", key="use_loaded"):
            set_formula(loaded.getvalue().decode("utf-8", errors="replace"))
            st.rerun()
with tools[3]:
    use_plain = not HAS_ACE or st.toggle("Plain text editor", value=False,
                                         help="Use this if the code editor doesn't load in your browser")

st.info("💡 **Formula Builder:** Start typing a variable name below and the editor will **autocomplete** it for you.")
ver = st.session_state.editor_version
if use_plain or not HAS_ACE:
    text = st.text_area("Formula", value=st.session_state.formula, height=500,
                        key=f"formula_text_{ver}", label_visibility="collapsed")
else:
    text = st_ace(value=st.session_state.formula, language="python", theme="chrome",
                  keybinding="vscode", show_gutter=True, auto_update=True, height=500,
                  wrap=True, key=f"formula_ace_{ver}")
if text is not None and text != st.session_state.formula:
    st.session_state.formula = text

with st.expander("Variable names and functions"):
    tab_vars, tab_funcs = st.tabs(["Variables", "Functions"])
    with tab_vars:
        vq = st.text_input("Search variables", placeholder="e.g. exam", key="var_search")
        vt = summary[["Variable", "Column", "Max points", "Blank"]] if len(summary) else summary
        if vq and len(vt):
            vt = vt[summary["Variable"].str.contains(vq, case=False) | summary["Column"].str.contains(vq, case=False)]
        st.dataframe(vt, hide_index=True, width="stretch", height=320,
                     column_config={"Variable": st.column_config.TextColumn("Formula name"),
                                    "Column": st.column_config.TextColumn("Original column"),
                                    "Max points": st.column_config.NumberColumn(format="%g")})
    with tab_funcs:
        for sig, doc in ge.FUNCTION_DOCS.items():
            st.markdown(f"`{sig}` — {doc}")

if st.button("🧮 Calculate grades", type="primary", width="stretch"):
    try:
        res = ge.run_formula(st.session_state.formula, ge.formula_inputs(ds), n_students)
        table = ge.build_results(ds, res)
        computed = [c for c in table.columns if c not in ds.students.columns]
        if not computed:
            raise ge.FormulaError("The formula doesn't compute anything yet. Add a line like "
                                  "`Final_Grade = 0.5 * Exam_1 + 0.5 * Exam_2`.")
        st.session_state.result = {"table": table, "warnings": res.warnings, "columns": computed,
                                   "formula": st.session_state.formula, "res": res,
                                   "when": now_text()}
        st.session_state.error = None
    except ge.FormulaError as e:
        st.session_state.error = str(e)
        st.session_state.result = None

if st.session_state.error:
    st.error(f"**Formula problem.** {st.session_state.error}")

# ==========================================
# STEP 4: RESULTS
# ==========================================
result = st.session_state.result
if result is None:
    finish()

st.header("4 · Results")
if result["formula"] != st.session_state.formula:
    st.warning("The formula has changed since these results were calculated. Press **Calculate grades** again.")
for w in result["warnings"]:
    st.warning(w)

table: pd.DataFrame = result["table"]
computed = result["columns"]
default_final = "Final_Grade" if "Final_Grade" in computed else computed[-1]
if st.session_state.get("final_col") not in computed:
    st.session_state.final_col = default_final
final_col = st.selectbox("Final grade column", computed, key="final_col",
                         help="Used for the summary, the chart and the default sort order")

vals = table[final_col].to_numpy(dtype=float)
finite = vals[np.isfinite(vals)]
s1, s2, s3, s4, s5 = st.columns(5)
if finite.size:
    s1.metric("Average", f"{finite.mean():.2f}")
    s2.metric("Median", f"{np.median(finite):.2f}")
    s3.metric("Std dev", f"{finite.std():.2f}", help="Standard deviation of the whole class (population, like Excel's STDEVP)")
    s4.metric("Lowest", f"{finite.min():.2f}")
    s5.metric("Highest", f"{finite.max():.2f}")
    with st.expander("Distribution", expanded=True):
        st.bar_chart(ge.histogram(vals), y="Students", height=220)

decimals = st.number_input("Decimal places (display and download)", min_value=0, max_value=6, value=2, step=1)
display = table.copy()
for c in computed:
    display[c] = ge._round_half_up(display[c].to_numpy(dtype=float), decimals)

search = st.text_input("Find a student", placeholder="Name, email or SID", key="student_search")
view = display
if search:
    id_cols = [c for c in ds.students.columns if c in display.columns]
    mask = np.zeros(len(display), dtype=bool)
    for c in id_cols:
        mask |= display[c].fillna("").str.contains(search, case=False, regex=False).to_numpy()
    view = display[mask]
view = view.sort_values(final_col, ascending=False, na_position="last")
st.dataframe(
    view, hide_index=True, width="stretch",
    column_config={c: st.column_config.NumberColumn(format=f"%.{decimals}f") for c in computed},
)
st.caption(f"Showing {len(view)} of {len(display)} students, sorted by {final_col} (highest first). "
           "Click a column header to sort differently.")

# ---- Downloads ----
st.subheader("Download")
info = [
    ("App version", ge.APP_VERSION),
    ("Calculated", result["when"]),
    ("Gradescope file", f"{gs_file.name} (SHA-256 {ge.file_fingerprint(gs_bytes)})"),
    ("iClicker file", f"{ic_file.name} (SHA-256 {ge.file_fingerprint(ic_bytes)})" if ic_file else "none"),
    ("Students", str(n_students)),
    ("Blank scores", "counted as 0"),
    ("Rounding", f"{decimals} decimal places, .5 rounds up, on Exported Grades only (calculation sheets unrounded)"),
    ("Final grade column", final_col),
] + [("Warning", w) for w in result["warnings"]] + [("Data note", n) for n in ds.notes]
d1, d2 = st.columns(2)
download = display.sort_values(final_col, ascending=False, na_position="last")
with d1:
    st.download_button("⬇️ Download Excel report (.xlsx)",
                       data=excel_report.build_report(
                           ds, result["res"], result["formula"], int(decimals), final_col, info,
                           [{"name": gs_file.name, "data": gs_bytes, "label": "Gradescope"}]
                           + ([{"name": ic_file.name, "data": ic_bytes, "label": "iClicker"}] if ic_file else [])),
                       file_name="Final_Grades.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                       width="stretch", type="primary")
with d2:
    st.download_button("⬇️ Download CSV (grades only)", data=ge.to_csv_bytes(download),
                       file_name="Final_Grades.csv", mime="text/csv", width="stretch")
st.caption("The Excel report: **Exported Grades** on the left (the results as fixed values, in the uploaded "
           "order, with a summary and distribution chart), then one sheet per formula line calculated by cell "
           "reference (e.g. Project, with the columns it adds up), then your uploaded files unchanged (named after "
           "the files), and **Settings & log** on the right (settings such as DROP, file fingerprints, rules, "
           "functions used and the formula). Excel drops leading zeros from SIDs when it opens a CSV; the .xlsx "
           "keeps them.")

footer()
