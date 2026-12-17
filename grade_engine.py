"""Core logic for the grade calculator: loading exports, merging, and a safe formula engine.

Kept free of Streamlit so it can be tested on its own (see tests/).
"""
from __future__ import annotations

import ast
import difflib
import io
import keyword
import math
import re
from dataclasses import dataclass, field

import numpy as np
import pandas as pd

# ==========================================
# NAMES
# ==========================================
GS_META_SUFFIXES = (" - Max Points", " - Submission Time", " - Lateness (H:M:S)")
IDENTITY_COLUMNS = ["First Name", "Last Name", "SID", "Email"]
# Columns that identify a student rather than hold a score (never turned into numbers).
NON_SCORE_COLUMNS = {
    "first name", "last name", "name", "student name", "sid", "student id", "email",
    "username", "user name", "student number", "id", "section", "total lateness (h:m:s)",
}


def clean_var_name(name: str) -> str:
    """Turn a CSV header into a formula variable name (same rules as before, so old formulas keep working)."""
    name = str(name).replace("%", "pct")
    clean = re.sub(r"\W+", "_", name.strip()).strip("_")
    if not clean:
        clean = "column"
    if re.match(r"^\d", clean):
        clean = "var_" + clean
    if keyword.iskeyword(clean) or clean in FUNCTION_NAMES or clean == "export":
        clean = clean + "_"
    return clean


def _is_score_column(col: str) -> bool:
    return col.strip().lower() not in NON_SCORE_COLUMNS and not col.endswith(GS_META_SUFFIXES)


def _normalize_email(s: pd.Series) -> pd.Series:
    return s.astype("string").str.strip().str.lower()


# ==========================================
# LOADING
# ==========================================
@dataclass
class GradeItem:
    var: str            # formula variable name
    column: str         # original column header
    source: str         # "Gradescope" or "iClicker"
    max_points: float | None


@dataclass
class Dataset:
    students: pd.DataFrame                  # identity columns, all text (keeps SID leading zeros)
    scores: pd.DataFrame                    # one numeric column per variable, NaN where blank
    items: dict[str, GradeItem]             # variable name -> item
    late: dict[str, pd.Series] = field(default_factory=dict)   # variable -> bool Series (submitted late)
    notes: list[str] = field(default_factory=list)              # merge / data problems worth showing


def _read_text_csv(data: bytes) -> pd.DataFrame:
    """Read every column as text so IDs like 012345678 keep their leading zeros."""
    df = pd.read_csv(io.BytesIO(data), dtype=str, keep_default_na=True, encoding="utf-8-sig")
    df.columns = [str(c).strip() for c in df.columns]
    return df


def _to_number(s: pd.Series) -> pd.Series:
    cleaned = s.astype("string").str.strip().str.rstrip("%").str.replace(",", "", regex=False)
    plain = cleaned.astype(object).where(cleaned.notna(), np.nan)
    return pd.to_numeric(plain, errors="coerce").astype(float)


def _lateness_hours(s: pd.Series) -> pd.Series:
    def parse(v):
        if not isinstance(v, str) or ":" not in v:
            return 0.0
        try:
            h, m, sec = (float(x) for x in v.split(":"))
            return h + m / 60 + sec / 3600
        except ValueError:
            return 0.0
    return s.map(parse)


def load_gradescope(data: bytes) -> pd.DataFrame:
    df = _read_text_csv(data)
    if "Email" not in df.columns:
        raise ValueError("This doesn't look like a Gradescope export: there is no 'Email' column.")
    df = df[df["Email"].notna() & (df["Email"].str.strip() != "")].copy()
    df["Email"] = _normalize_email(df["Email"])
    return df.reset_index(drop=True)


def load_iclicker(data: bytes) -> tuple[pd.DataFrame, dict[str, float]]:
    """Returns the student rows and the 'Possible Points' row (column -> max points), if present."""
    df = _read_text_csv(data)
    possible: dict[str, float] = {}
    first = df.iloc[:, 0].astype("string")
    possible_rows = df[first.str.contains("possible", case=False, na=False)]
    if not possible_rows.empty:
        row = possible_rows.iloc[0]
        for col in df.columns:
            val = _to_number(pd.Series([row[col]])).iloc[0]
            if pd.notna(val):
                possible[col] = float(val)
    if "Email" not in df.columns:
        raise ValueError("The iClicker file has no 'Email' column, so it can't be matched to Gradescope.")
    df = df[df["Email"].notna() & (df["Email"].str.strip() != "")].copy()
    df["Email"] = _normalize_email(df["Email"])
    return df.reset_index(drop=True), possible


def build_dataset(gs: pd.DataFrame, ic: pd.DataFrame | None = None,
                  ic_possible: dict[str, float] | None = None) -> Dataset:
    notes: list[str] = []
    for label, frame in (("Gradescope", gs), ("iClicker", ic)):
        if frame is not None:
            dupes = frame["Email"][frame["Email"].duplicated()].unique().tolist()
            if dupes:
                notes.append(f"{label} lists these emails more than once (only the first row is used): "
                             + ", ".join(dupes))
    gs = gs.drop_duplicates("Email")
    if ic is not None:
        ic = ic.drop_duplicates("Email")

    # --- Roster: everyone in either file, matched by email ---
    if ic is not None:
        roster = pd.merge(gs[["Email"]], ic[["Email"]], on="Email", how="outer", indicator=True)
        only_gs = roster.loc[roster["_merge"] == "left_only", "Email"].tolist()
        only_ic = roster.loc[roster["_merge"] == "right_only", "Email"].tolist()
        if only_gs:
            notes.append(f"{len(only_gs)} student(s) are in Gradescope but not iClicker (their iClicker "
                         "scores count as 0): " + ", ".join(only_gs))
        if only_ic:
            notes.append(f"{len(only_ic)} student(s) are in iClicker but not Gradescope (their Gradescope "
                         "scores count as 0): " + ", ".join(only_ic))
        emails = pd.concat([gs["Email"], ic.loc[ic["Email"].isin(only_ic), "Email"]], ignore_index=True)
    else:
        emails = gs["Email"]

    gs_i = gs.set_index("Email").reindex(emails)
    ic_i = ic.set_index("Email").reindex(emails) if ic is not None else None

    # --- Identity columns (text) ---
    students = pd.DataFrame(index=range(len(emails)))
    for col in ("First Name", "Last Name", "SID"):
        if col in gs_i.columns:
            students[col] = gs_i[col].to_numpy()
    students["Email"] = emails.to_numpy()
    if ic_i is not None:
        for col in ("Student ID", "Name", "Student Name"):
            if col in ic_i.columns:
                students[f"iClicker {col}"] = ic_i[col].to_numpy()
        # Students only in iClicker have no Gradescope name; show their iClicker name instead.
        for name_col in ("iClicker Name", "iClicker Student Name"):
            if name_col in students.columns:
                if "First Name" not in students.columns:
                    students.insert(0, "First Name", pd.NA)
                missing = students["First Name"].isna()
                students.loc[missing, "First Name"] = students.loc[missing, name_col]
                break
    students = students.astype("string")

    # --- Score columns ---
    items: dict[str, GradeItem] = {}
    scores: dict[str, pd.Series] = {}
    late: dict[str, pd.Series] = {}

    def add(col: str, frame: pd.DataFrame, source: str, max_points, late_col: str | None):
        var = clean_var_name(col)
        if var in items:
            var = f"{var}_iclicker" if source == "iClicker" else var
        base, i = var, 1
        while var in items:
            var, i = f"{base}_{i}", i + 1
        values = _to_number(frame[col]).reset_index(drop=True)
        if values.notna().sum() == 0 and frame[col].notna().sum() > 0:
            return  # a text column (e.g. a status), not a score
        items[var] = GradeItem(var, col, source, max_points)
        scores[var] = values
        if late_col and late_col in frame.columns:
            late[var] = (_lateness_hours(frame[late_col]) > 0).reset_index(drop=True)

    for col in gs.columns:
        if col == "Email" or not _is_score_column(col):
            continue
        mp = None
        if f"{col} - Max Points" in gs_i.columns:
            mp_vals = _to_number(gs_i[f"{col} - Max Points"]).dropna()
            mp = float(mp_vals.iloc[0]) if not mp_vals.empty else None
        add(col, gs_i, "Gradescope", mp, f"{col} - Lateness (H:M:S)")
    if ic_i is not None:
        for col in ic.columns:
            if col == "Email" or not _is_score_column(col):
                continue
            add(col, ic_i, "iClicker", (ic_possible or {}).get(col), None)

    return Dataset(students=students, scores=pd.DataFrame(scores), items=items, late=late, notes=notes)


def item_summary(ds: Dataset) -> pd.DataFrame:
    """One row per grade item: what the formula calls it and anything worth checking."""
    n = len(ds.students)
    rows = []
    for var, it in ds.items.items():
        s = ds.scores[var]
        blank = int(s.isna().sum())
        late = int(ds.late[var].sum()) if var in ds.late else 0
        flags = []
        if blank == n:
            flags.append("No scores at all")
        elif blank:
            flags.append(f"{blank} blank")
        if late:
            flags.append(f"{late} late")
        if it.max_points == 0:
            flags.append("Worth 0 points")
        if it.max_points and s.max() > it.max_points:
            flags.append("Score above max")
        rows.append({
            "Variable": var,
            "Column": it.column,
            "Source": it.source,
            "Max points": it.max_points,
            "Average": round(float(s.mean()), 2) if s.notna().any() else None,
            "Blank": blank,
            "Late": late,
            "Check": ", ".join(flags),
        })
    return pd.DataFrame(rows)


# ==========================================
# FORMULA ENGINE
# ==========================================
class FormulaError(Exception):
    def __init__(self, message: str, line: int | None = None):
        self.line = line
        super().__init__(f"Line {line}: {message}" if line else message)


def _as_array(x, n):
    a = np.asarray(x, dtype=float)
    return np.broadcast_to(a, (n,)) if a.ndim == 0 else a


def _stack(args, n, fname):
    if not args:
        raise ValueError(f"{fname}() needs at least one value")
    return np.vstack([_as_array(a, n) for a in args])


def _round_half_up(x, digits=0):
    digits = int(digits)
    f = 10.0 ** digits
    # Same rule as Excel's ROUND: .5 rounds away from zero. The inner round removes float noise
    # (84.45 is stored as 84.4499999...).
    a = np.asarray(x, dtype=float)
    return np.sign(a) * np.floor(np.round(np.abs(a) * f, 6) + 0.5) / f


def _make_functions(n):
    def f_max(*a): return _stack(a, n, "max").max(axis=0)
    def f_min(*a): return _stack(a, n, "min").min(axis=0)
    def f_sum(*a): return _stack(a, n, "sum").sum(axis=0)
    def f_mean(*a): return _stack(a, n, "mean").mean(axis=0)

    def f_drop_lowest(k, *a):
        if np.ndim(k) != 0:
            raise ValueError("drop_lowest(k, ...): k must be a single number, not a column")
        k_f = float(k)
        if k_f != int(k_f) or k_f < 0:
            raise ValueError(f"drop_lowest(k, ...): k must be a whole number 0 or more (got {k_f:g})")
        k_i = int(k_f)
        if k_i >= len(a):
            raise ValueError(f"drop_lowest({k_i}, ...) would drop all {len(a)} items given")
        # Rounded to 9 decimals to clear float noise, so the app and the Excel version (which adds the
        # items and takes off the smallest) give exactly the same number: 12.5, never 12.4999999999.
        return np.round(np.sort(_stack(a, n, "drop_lowest"), axis=0)[k_i:].sum(axis=0), 9)

    def f_round(x, digits=0):
        if np.ndim(digits) != 0:
            raise ValueError("round(x, digits): digits must be a single number")
        if not float(digits).is_integer() or not 0 <= digits <= 10:
            raise ValueError("round(x, digits): digits must be a whole number from 0 to 10")
        return _round_half_up(x, digits)

    def f_clip(x, low, high): return np.clip(_as_array(x, n), low, high)
    def f_where(cond, a, b): return np.where(_as_array(cond, n) != 0, _as_array(a, n), _as_array(b, n))
    def f_class_mean(x): return float(np.mean(_as_array(x, n)))
    def f_class_max(x): return float(np.max(_as_array(x, n)))

    return {
        "max": f_max, "min": f_min, "sum": f_sum, "mean": f_mean,
        "drop_lowest": f_drop_lowest, "round": f_round,
        "abs": lambda x: np.abs(_as_array(x, n)),
        # Rounded to 9 decimals first to clear float noise, like round(): ceil(90.00000000000001) is 90.
        "floor": lambda x: np.floor(np.round(_as_array(x, n), 9)),
        "ceil": lambda x: np.ceil(np.round(_as_array(x, n), 9)),
        "clip": f_clip, "where": f_where,
        "class_mean": f_class_mean, "class_max": f_class_max,
    }


FUNCTION_DOCS = {
    "max(a, b, ...)": "Highest of the items, per student.",
    "min(a, b, ...)": "Lowest of the items, per student.",
    "sum(a, b, ...)": "Total of the items, per student.",
    "mean(a, b, ...)": "Average of the items, per student.",
    "drop_lowest(k, a, b, ...)": "Drops each student's k lowest items and returns the total of the rest.",
    "round(x, digits)": "Rounds to `digits` decimal places; .5 rounds up (89.5 → 90), like Excel.",
    "abs(x) / floor(x) / ceil(x)": "Absolute value, round down, round up.",
    "clip(x, low, high)": "Keeps x between low and high, e.g. clip(Final_Grade, 0, 100).",
    "where(condition, a, b)": "a where the condition is true, else b, e.g. where(Exam_3 > Exam_1, Exam_3, Exam_1).",
    "class_mean(x) / class_max(x)": "One number for the whole class, e.g. for curving.",
    "export(a, b, ...)": "Which computed columns go in the download, in this order.",
}
FUNCTION_NAMES = {"max", "min", "sum", "mean", "drop_lowest", "round", "abs", "floor", "ceil",
                  "clip", "where", "class_mean", "class_max"}

_BINOPS = {
    ast.Add: np.add, ast.Sub: np.subtract, ast.Mult: np.multiply, ast.Div: np.divide,
    ast.Pow: np.power, ast.Mod: np.mod, ast.FloorDiv: lambda a, b: np.floor(np.round(np.true_divide(a, b), 9)),
    # & and | combine comparisons, e.g. where((Exam_1 > 50) & (Exam_2 > 50), 1, 0)
    ast.BitAnd: lambda a, b: np.logical_and(a, b).astype(float),
    ast.BitOr: lambda a, b: np.logical_or(a, b).astype(float),
}
_CMPOPS = {
    ast.Gt: np.greater, ast.GtE: np.greater_equal, ast.Lt: np.less, ast.LtE: np.less_equal,
    ast.Eq: np.equal, ast.NotEq: np.not_equal,
}


@dataclass
class FormulaResult:
    values: dict[str, object]          # every variable the formula created, in order (arrays or numbers)
    export: list[str] | None           # names from export(...), if given
    warnings: list[str]
    # For each drop_lowest call: {"line", "target", "k", "labels", "dropped": per-student list of dropped labels}
    drops: list[dict] = field(default_factory=list)
    lines: dict[str, int] = field(default_factory=dict)   # variable -> line it was (last) assigned on
    inputs_used: list[str] = field(default_factory=list)  # uploaded columns the formula read, in order
    steps: list[dict] = field(default_factory=list)       # every assignment in order: name, line, value, expr


def _prepare(text: str) -> str:
    # A space after a line-continuation backslash is invisible but breaks Python; strip trailing spaces.
    return "\n".join(line.rstrip() for line in text.replace("\r\n", "\n").split("\n"))


def run_formula(text: str, data: dict[str, np.ndarray], n: int) -> FormulaResult:
    """Run a grading formula. `data` maps variable names to per-student arrays (blank = 0).
    Every problem comes back as a FormulaError with a message for the user, never as a crash."""
    try:
        with np.errstate(over="ignore", invalid="ignore", divide="ignore"):
            return _run_formula(text, data, n)
    except FormulaError:
        raise
    except RecursionError:
        raise FormulaError("This formula is nested too deeply; split it over several lines") from None
    except (OverflowError, MemoryError, ValueError, TypeError) as e:
        raise FormulaError(f"The formula couldn't be calculated ({e})") from None


def _run_formula(text: str, data: dict[str, np.ndarray], n: int) -> FormulaResult:
    try:
        tree = ast.parse(_prepare(text), mode="exec")
    except SyntaxError as e:
        hint = ""
        if e.msg and "unexpected character after line continuation" in e.msg:
            hint = " (something follows a \\ on this line; a \\ must be the very last character)"
        elif e.msg and ("was never closed" in e.msg or "unexpected EOF" in e.msg):
            hint = " (a bracket is opened but never closed)"
        raise FormulaError(f"Can't read this line: {e.msg}{hint}", e.lineno) from None

    funcs = _make_functions(n)
    env: dict[str, object] = {}
    created: dict[str, object] = {}
    export: list[str] | None = None
    warnings: list[str] = []
    known = set(data)

    def lookup(name: str, line: int):
        if name in env:
            return env[name]
        if name in data:
            if name not in inputs_used:
                inputs_used.append(name)
            return data[name]
        if name in funcs:
            raise FormulaError(f"`{name}` is a function; use it with brackets, e.g. {name}(...)", line)
        close = difflib.get_close_matches(name, list(known | set(env)), n=3, cutoff=0.6)
        hint = f" Did you mean {', '.join('`' + c + '`' for c in close)}?" if close else \
            " Check the spelling against the variable list."
        raise FormulaError(f"Unknown variable `{name}`.{hint}", line)

    def ev(node):
        line = getattr(node, "lineno", None)
        if isinstance(node, ast.Constant):
            if isinstance(node.value, bool) or not isinstance(node.value, (int, float)):
                raise FormulaError("Only numbers are allowed as constants", line)
            return float(node.value)
        if isinstance(node, ast.Name):
            return lookup(node.id, line)
        if isinstance(node, ast.BinOp):
            op = _BINOPS.get(type(node.op))
            if op is None:
                raise FormulaError("Unsupported operator", line)
            with np.errstate(divide="ignore", invalid="ignore"):
                return op(ev(node.left), ev(node.right))
        if isinstance(node, ast.UnaryOp):
            if isinstance(node.op, ast.USub):
                return np.negative(ev(node.operand))
            if isinstance(node.op, ast.UAdd):
                return ev(node.operand)
            raise FormulaError("Unsupported operator", line)
        if isinstance(node, ast.Compare):
            left = ev(node.left)
            result = None
            for op, comp in zip(node.ops, node.comparators):
                fn = _CMPOPS.get(type(op))
                if fn is None:
                    raise FormulaError("Unsupported comparison", line)
                right = ev(comp)
                part = fn(left, right)
                result = part if result is None else np.logical_and(result, part)
                left = right
            return np.asarray(result, dtype=float) if np.ndim(result) else float(result)
        if isinstance(node, ast.Call):
            if not isinstance(node.func, ast.Name):
                raise FormulaError("Only the built-in functions can be called", line)
            name = node.func.id
            if name == "export":
                raise FormulaError("export(...) must be on its own line", line)
            if name not in funcs:
                close = difflib.get_close_matches(name, list(funcs), n=1)
                hint = f" Did you mean `{close[0]}`?" if close else ""
                raise FormulaError(f"Unknown function `{name}`.{hint}", line)
            if node.keywords:
                raise FormulaError(f"{name}() doesn't take named arguments", line)
            args = [ev(a) for a in node.args]
            try:
                with np.errstate(divide="ignore", invalid="ignore"):
                    out = funcs[name](*args)
                if name == "drop_lowest":
                    _record_drop(node, args, line)
                return out
            except FormulaError:
                raise
            except TypeError:
                raise FormulaError(f"Wrong number of values given to {name}()", line) from None
            except ValueError as e:
                raise FormulaError(str(e), line) from None
        if isinstance(node, ast.BoolOp):
            raise FormulaError("Use & and | inside where(...), not `and` / `or`", line)
        if isinstance(node, ast.IfExp):
            raise FormulaError("Use where(condition, a, b) instead of `a if condition else b`", line)
        raise FormulaError(f"This kind of expression isn't supported ({type(node).__name__})", line)

    drops: list[dict] = []
    steps: list[dict] = []
    lines: dict[str, int] = {}
    inputs_used: list[str] = []
    current = {"target": None}

    def _record_drop(node, args, line):
        """Remember which items each student had dropped, so the result can be checked by hand."""
        k = int(float(args[0]))
        labels = [ast.unparse(a) for a in node.args[1:]]
        stacked = _stack(args[1:], n, "drop_lowest")
        order = np.argsort(stacked, axis=0, kind="stable")[:k]   # same items np.sort leaves out
        dropped = [[labels[i] for i in sorted(order[:, s])] for s in range(n)]
        drops.append({"line": line, "target": current["target"], "k": k, "labels": labels, "dropped": dropped})

    for stmt in tree.body:
        line = stmt.lineno
        if isinstance(stmt, ast.Assign) and len(stmt.targets) == 1 and isinstance(stmt.targets[0], ast.Name):
            current["target"] = stmt.targets[0].id
        if isinstance(stmt, ast.Assign):
            if len(stmt.targets) != 1 or not isinstance(stmt.targets[0], ast.Name):
                raise FormulaError("Write one name on the left of `=`, e.g. Final_Grade = ...", line)
            name = stmt.targets[0].id
            if name in funcs or name == "export":
                raise FormulaError(f"`{name}` is a built-in function; pick another name", line)
            if name in data and name not in env:
                warnings.append(f"Line {line}: `{name}` replaces the uploaded column with the same name.")
            value = ev(stmt.value)
            if np.ndim(value) == 0:
                value = float(value)
                if not math.isfinite(value):
                    warnings.append(f"Line {line}: `{name}` is not a number (usually a division by zero "
                                    "or a number too large).")
            else:
                value = np.asarray(value, dtype=float)
                bad = int((~np.isfinite(value)).sum())
                if bad:
                    warnings.append(f"Line {line}: `{name}` is not a number for {bad} student(s) "
                                    "(usually a division by zero).")
            env[name] = value
            lines[name] = line
            created.pop(name, None)
            created[name] = value
            steps.append({"name": name, "line": line, "value": value, "expr": stmt.value})
        elif isinstance(stmt, ast.Expr) and isinstance(stmt.value, ast.Call) \
                and isinstance(stmt.value.func, ast.Name) and stmt.value.func.id == "export":
            names = []
            for a in stmt.value.args:
                if not isinstance(a, ast.Name):
                    raise FormulaError("export(...) takes variable names only", line)
                lookup(a.id, line)  # raises a helpful error if unknown
                names.append(a.id)
            export = names
        elif isinstance(stmt, ast.Expr):
            raise FormulaError("This line doesn't save its result; write `Name = ...`", line)
        else:
            raise FormulaError("Only `Name = formula` lines and export(...) are allowed", line)

    if export:
        for nm in export:
            if nm in env and np.ndim(env[nm]) == 0:
                warnings.append(f"`{nm}` is a single number, so it will be the same for every student.")
    return FormulaResult(values=created, export=export, warnings=warnings, drops=drops, lines=lines,
                         inputs_used=inputs_used, steps=steps)


def formula_inputs(ds: Dataset) -> dict[str, np.ndarray]:
    """Per-student arrays for the formula: blank scores count as 0."""
    return {v: ds.scores[v].fillna(0).to_numpy(dtype=float) for v in ds.items}


def build_results(ds: Dataset, res: FormulaResult) -> pd.DataFrame:
    """Identity columns, then exported (or all computed per-student) columns."""
    n = len(ds.students)
    out = ds.students.copy()
    if res.export:
        names = res.export
    else:
        names = [k for k, v in res.values.items() if np.ndim(v) != 0]
    for nm in names:
        if nm in res.values:
            val = res.values[nm]
        else:
            val = ds.scores[nm].fillna(0).to_numpy(dtype=float)  # an uploaded column; blank counts as 0
        out[nm] = _as_array(val, n).copy()
    return out


# ==========================================
# AUDIT: show the work
# ==========================================
APP_VERSION = "2.0"


def _fmt(v: float) -> str:
    if not np.isfinite(v):
        return "not a number"
    text = f"{v:.6g}" if abs(v) < 1e15 else f"{v:.6e}"
    return f"({text})" if v < 0 else text


class _PlugIn(ast.NodeTransformer):
    """Replace each variable name with this student's number (function names stay)."""

    def __init__(self, lookup):
        self.lookup = lookup

    def visit_Call(self, node):
        node.args = [self.visit(a) for a in node.args]
        return node

    def visit_Name(self, node):
        return ast.copy_location(ast.Name(id=_fmt(self.lookup(node.id)), ctx=ast.Load()), node)


def student_breakdown(ds: Dataset, res: FormulaResult, row: int) -> list[dict]:
    """Each formula line for one student: the formula, the same formula with their numbers, and the result."""
    n = len(ds.students)
    inputs = formula_inputs(ds)
    env: dict[str, float] = {}

    def lookup(name):
        if name in env:
            return env[name]
        return float(inputs[name][row])

    out = []
    for step in res.steps:
        expr = step["expr"]
        names = {x.id for x in ast.walk(expr) if isinstance(x, ast.Name)} - FUNCTION_NAMES
        blanks = sorted(nm for nm in names if nm not in env and nm in ds.scores and pd.isna(ds.scores[nm].iloc[row]))
        worked = ast.unparse(_PlugIn(lookup).visit(ast.parse(ast.unparse(expr), mode="eval")).body)
        value = float(_as_array(step["value"], n)[row])
        dropped = [d["dropped"][row] for d in res.drops if d["target"] == step["name"] and d["line"] == step["line"]]
        out.append({
            "line": step["line"], "name": step["name"], "formula": ast.unparse(expr), "worked": worked,
            "value": value, "blank_inputs": blanks, "dropped": dropped,
            "drop_counts": [(d["k"], len(d["labels"])) for d in res.drops
                            if d["target"] == step["name"] and d["line"] == step["line"]],
        })
        env[step["name"]] = value
    return out


def file_fingerprint(data: bytes) -> str:
    import hashlib
    return hashlib.sha256(data).hexdigest()


# ==========================================
# TEMPLATE
# ==========================================
def _wrap(names: list[str], per_line: int = 3, indent: str = "    ") -> str:
    chunks = [", ".join(names[i:i + per_line]) for i in range(0, len(names), per_line)]
    return (", \\\n" + indent).join(chunks)


def _num(x) -> str:
    return f"{x:g}"


PRESET_ECE50024 = '# ECE 50024 (Fall 2026) grading\n#   Exam 1, Exam 2, Exam 3, Weekly Quiz, Project: 20% each\n#   Weekly Quiz: 36 quizzes of 10 points, lowest DROP dropped (decide 3 to 6)\n#   Project (100 pts): First Submission 10 + Second Submission 10\n#                      + Final Part A paper 70 + Final Part B LLM reflection 10\n#   Course Evaluation Bonus: +1% of the final grade\n\nDROP = 6\n\nQuiz_Kept = drop_lowest(DROP, \\\n    Quiz_for_Lecture_1, Quiz_for_Lecture_2, Quiz_for_Lecture_3, Quiz_for_Lecture_4, \\\n    Quiz_for_Lecture_5, Quiz_for_Lecture_6, Quiz_for_Lecture_7, Quiz_for_Lecture_8, \\\n    Quiz_for_Lecture_9, Quiz_for_Lecture_10, Quiz_for_Lecture_11, Quiz_for_Lecture_12, \\\n    Quiz_for_Lecture_13, Quiz_for_Lecture_14, Quiz_for_Lecture_15, Quiz_for_Lecture_16, \\\n    Quiz_for_Lecture_17, Quiz_for_Lecture_18, Quiz_for_Lecture_19, Quiz_for_Lecture_20, \\\n    Quiz_for_Lecture_21, Quiz_for_Lecture_22, Quiz_for_Lecture_23, Quiz_for_Lecture_24_Transformer, \\\n    Quiz_for_Lecture_25_Applications, Quiz_for_Lecture_26_Score_Langevin, \\\n    Quiz_for_Lecture_27_Matching_Techniques, Quiz_for_Lecture_28_Inverse_Problem, \\\n    Quiz_for_Lecture_29, Quiz_for_Lecture_30, Quiz_for_Lecture_31, Quiz_for_Lecture_32, \\\n    Quiz_for_Lecture_33, Quiz_for_Lecture_34, Quiz_for_Lecture_35, Quiz_for_Lecture_36 \\\n)\nQuiz_Pct = Quiz_Kept * 100 / (10 * (36 - DROP))\n\nProject = First_Submission + Second_Submission_Report + Final_Submission_A_Main_Research_Paper + Final_Submission_B_LLM_Reflection_Report\n\nFinal_Grade = 0.2*Exam_1 + 0.2*Exam_2 + 0.2*Exam_3 + 0.2*Quiz_Pct + 0.2*Project + Course_Evaluation_Bonus\n\nexport(Exam_1, Exam_2, Exam_3, Quiz_Pct, Project, Course_Evaluation_Bonus, Final_Grade)\n'


def formula_needs(text: str) -> set[str]:
    """Uploaded-column names a formula reads (names it uses but never assigns)."""
    try:
        tree = ast.parse(_prepare(text))
    except SyntaxError:
        return set()
    assigned = {t.id for node in ast.walk(tree) if isinstance(node, ast.Assign)
                for t in node.targets if isinstance(t, ast.Name)}
    called = {node.func.id for node in ast.walk(tree)
              if isinstance(node, ast.Call) and isinstance(node.func, ast.Name)}
    used = {node.id for node in ast.walk(tree) if isinstance(node, ast.Name)}
    return used - assigned - called


def preset_name(ds: Dataset) -> str:
    """Which preset fits the upload: the ECE 50024 one when all its columns are present."""
    return "ECE 50024" if formula_needs(PRESET_ECE50024) <= set(ds.items) else "generic"


def starter_formula(ds: Dataset) -> str:
    """The ECE 50024 formula when the upload has its columns; otherwise one built from the columns."""
    if preset_name(ds) == "ECE 50024":
        return PRESET_ECE50024
    return generic_formula(ds)


def generic_formula(ds: Dataset) -> str:
    """A ready-to-edit formula built from the uploaded columns."""
    items = list(ds.items.values())

    def pick(pattern, exclude=r"practice|honorlock|make.?up|bonus"):
        return [it for it in items if re.search(pattern, it.column, re.I) and not re.search(exclude, it.column, re.I)]

    exams = [it for it in pick(r"\bexam\b|midterm") if not re.search(r"day one", it.column, re.I)]
    quizzes = sorted(pick(r"quiz"), key=lambda it: [int(t) if t.isdigit() else t.lower()
                                                     for t in re.split(r"(\d+)", it.column)])
    used = {it.var for it in exams + quizzes}
    others = [it for it in items if it.var not in used]

    lines = [
        "# Starter formula built from your columns. Change the weights to match your syllabus.",
        "# Blank scores count as 0. A line can continue inside brackets, or after a \\ at its end.",
        "",
    ]
    parts = []
    if exams:
        lines.append("# Exams, each converted to a percentage")
        for it in exams:
            mp = it.max_points or 100
            lines.append(f"{it.var}_pct = {it.var} * 100 / {_num(mp)}")
            parts.append(f"{it.var}_pct")
        lines.append("")
    if quizzes:
        mp = quizzes[0].max_points or 10
        if len({q.max_points for q in quizzes}) > 1:
            lines.append("# NOTE: these quizzes don't all have the same max points; check the denominator below.")
        lines.append(f"# Quizzes: drop each student's lowest DROP of {len(quizzes)}, then convert to a percentage")
        lines.append("DROP = 0")
        lines.append("Quiz_Kept = drop_lowest(DROP, \\\n    " + _wrap([q.var for q in quizzes]) + " \\\n)")
        lines.append(f"Quiz_Pct = Quiz_Kept * 100 / ({_num(mp)} * ({len(quizzes)} - DROP))")
        lines.append("")
        parts.append("Quiz_Pct")
    if parts:
        w = round(1 / len(parts), 4)
        lines.append("# Weighted total: the weights should add up to 1")
        lines.append("Final_Grade = " + " + ".join(f"{_num(w)} * {p}" for p in parts))
        lines.append("")
        lines.append("export(" + ", ".join(parts + ["Final_Grade"]) + ")")
    else:
        first = items[0].var if items else "Score"
        lines.append(f"Final_Grade = {first}")
        lines.append("")
        lines.append("export(Final_Grade)")
    if others:
        lines.append("")
        lines.append("# Other columns you can use:")
        for i in range(0, len(others), 3):
            lines.append("#   " + ", ".join(it.var for it in others[i:i + 3]))
    return "\n".join(lines) + "\n"


def histogram(values: np.ndarray, width: int = 5) -> pd.DataFrame:
    v = values[np.isfinite(values)]
    if v.size == 0:
        return pd.DataFrame({"Students": []})
    lo = int(math.floor(v.min() / width) * width)
    top = int(math.ceil(v.max() / width) * width)
    if top == lo:
        top = lo + width
    edges = list(range(lo, top, width))
    counts = [int(((v >= e) & (v < e + width)).sum()) for e in edges]
    counts[-1] += int((v == top).sum())  # a perfect score (e.g. exactly 100) goes in the last bar
    labels = [f"{e}–{e + width}" for e in edges]
    return pd.DataFrame({"Students": counts}, index=pd.Index(labels, name="Score range"))


_CSV_FORMULA_START = ("=", "+", "-", "@", "\t", "\r")


def to_csv_bytes(df: pd.DataFrame) -> bytes:
    """CSV for download. Text that starts like a formula (=, +, -, @) gets a leading ' so a spreadsheet
    opening the file shows it as text instead of running it (CSV injection)."""
    safe = df.copy()
    for col in safe.columns:
        if not pd.api.types.is_numeric_dtype(safe[col]):
            safe[col] = safe[col].map(lambda v: "'" + v if isinstance(v, str) and v.startswith(_CSV_FORMULA_START)
                                      else v)
    return safe.to_csv(index=False).encode("utf-8-sig")


def to_excel(df: pd.DataFrame) -> bytes:
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name="Final Grades")
        ws = writer.sheets["Final Grades"]
        for i, col in enumerate(df.columns, start=1):
            width = max(len(str(col)), *(len(str(x)) for x in df[col].head(200))) if len(df) else len(str(col))
            ws.column_dimensions[ws.cell(row=1, column=i).column_letter].width = min(width + 2, 40)
    return output.getvalue()
