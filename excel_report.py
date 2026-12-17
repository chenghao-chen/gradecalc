"""The downloadable Excel report, written with live formulas.

Every computed cell is an Excel formula that points at the cells it depends on, so anyone can click a
grade and follow it back to the uploaded scores. Each formula cell also stores the value the app
computed, so the file shows correct numbers even in viewers that don't recalculate; Excel recalculates
everything when it opens the file.
"""
from __future__ import annotations

import ast
import io
import math
import re

import numpy as np
import xlsxwriter
from xlsxwriter.utility import xl_col_to_name

import grade_engine as ge



class Unsupported(Exception):
    """This piece of the formula has no Excel equivalent here; the column is written as values."""


def _num(v: float) -> str:
    if float(v).is_integer():
        return str(int(v))
    return f"{v:.15g}"


def _is_valid_defined_name(name: str) -> bool:
    if not re.fullmatch(r"[A-Za-z_][A-Za-z0-9_.]{0,254}", name):
        return False
    if re.fullmatch(r"[A-Za-z]{1,3}\d*", name):          # looks like a cell or column, e.g. Q1 or K
        return False
    if re.fullmatch(r"[RrCc]\d*|[Rr]\d*[Cc]\d*", name):   # looks like an R1C1 reference
        return False
    return name.upper() not in {"TRUE", "FALSE"}


# Precedence for printing formulas with only the brackets they need.
_ATOM, _POW, _UNARY, _MUL, _ADD = 9, 4, 3, 2, 1


class _Translator:
    """Turns a formula line into Excel. `on_calc` True: a cell in a table on the details sheet, whose
    columns are in `loc` and whose first student is on Excel row `base`. False: a cell on Settings."""

    def __init__(self, n_students: int):
        self.n = n_students
        self.loc: dict[str, tuple] = {}     # name -> ("col", column in the current table) or ("scalar", ref)
        self.base = 2                       # Excel row of the current table's first student
        self.ranges: dict[str, str] = {}    # per-student name -> its whole column, for use from Settings

    def col_ref(self, idx: int, row: int | None, on_calc: bool) -> str:
        if row is None or not on_calc:
            raise Unsupported("a per-student value used where one number is needed")
        return f"{xl_col_to_name(idx)}{self.base + row}"

    def col_range_of(self, name: str, on_calc: bool) -> str:
        kind, where = self.loc.get(name, (None, None))
        if on_calc and kind == "col":
            letter = xl_col_to_name(where)
            return f"${letter}${self.base}:${letter}${self.base + self.n - 1}"
        if name in self.ranges:
            return self.ranges[name]
        raise Unsupported("a class-wide value of an expression")

    # Returns (text, precedence)
    def ex(self, node, row, on_calc):
        if isinstance(node, ast.Constant):
            return _num(float(node.value)), _ATOM
        if isinstance(node, ast.Name):
            if node.id not in self.loc:
                raise Unsupported(f"{node.id} here")
            kind, where = self.loc[node.id]
            if kind == "scalar":
                return where, _ATOM
            return self.col_ref(where, row, on_calc), _ATOM
        if isinstance(node, ast.UnaryOp):
            text, p = self.ex(node.operand, row, on_calc)
            if p < _ATOM:
                text = f"({text})"
            if isinstance(node.op, ast.UAdd):
                return text, _ATOM
            return f"-{text}", _UNARY
        if isinstance(node, ast.BinOp) and not isinstance(node.op, (ast.BitAnd, ast.BitOr)):
            return self.binop(node, row, on_calc)
        if isinstance(node, ast.Compare) or (isinstance(node, ast.BinOp)
                                             and isinstance(node.op, (ast.BitAnd, ast.BitOr))):
            return f"IF({self.cond(node, row, on_calc)},1,0)", _ATOM
        if isinstance(node, ast.Call):
            return self.call(node, row, on_calc), _ATOM
        raise Unsupported(type(node).__name__)

    def cond(self, node, row, on_calc) -> str:
        """A true/false Excel expression (comparisons, AND, OR); anything else counts as true when not 0."""
        if isinstance(node, ast.Compare):
            parts = []
            left = node.left
            ops = {ast.Gt: ">", ast.GtE: ">=", ast.Lt: "<", ast.LtE: "<=", ast.Eq: "=", ast.NotEq: "<>"}
            for op, right in zip(node.ops, node.comparators):
                a, _ = self.ex(left, row, on_calc)
                b, _ = self.ex(right, row, on_calc)
                parts.append(f"{a}{ops[type(op)]}{b}")
                left = right
            return parts[0] if len(parts) == 1 else f"AND({','.join(parts)})"
        if isinstance(node, ast.BinOp) and isinstance(node.op, (ast.BitAnd, ast.BitOr)):
            fn = "AND" if isinstance(node.op, ast.BitAnd) else "OR"
            return f"{fn}({self.cond(node.left, row, on_calc)},{self.cond(node.right, row, on_calc)})"
        text, _ = self.ex(node, row, on_calc)
        return f"({text})<>0"

    def binop(self, node, row, on_calc):
        a, pa = self.ex(node.left, row, on_calc)
        b, pb = self.ex(node.right, row, on_calc)
        op = type(node.op)
        if op is ast.Mod:
            return f"MOD({a},{b})", _ATOM
        if op is ast.FloorDiv:
            return (f"INT(ROUND({a}/{b},9))" if pa >= _MUL and pb == _ATOM else f"INT(ROUND(({a})/({b}),9))"), _ATOM
        if op is ast.Pow:
            # Excel's ^ groups left to right and binds looser than a leading minus, so bracket both sides.
            return f"{a if pa == _ATOM else '(' + a + ')'}^{b if pb == _ATOM else '(' + b + ')'}", _POW
        sym, prec = {ast.Add: ("+", _ADD), ast.Sub: ("-", _ADD), ast.Mult: ("*", _MUL), ast.Div: ("/", _MUL)}[op]
        if pa < prec:
            a = f"({a})"
        if pb < prec or (pb == prec and op in (ast.Sub, ast.Div)):
            b = f"({b})"
        return f"{a}{sym}{b}", prec

    def call(self, node, row, on_calc):
        name = node.func.id
        args = node.args

        def each():
            return [self.ex(a, row, on_calc)[0] for a in args]

        simple = {"max": "MAX", "min": "MIN", "sum": "SUM", "mean": "AVERAGE", "abs": "ABS"}
        if name in simple:
            return f"{simple[name]}({','.join(each())})"
        if name == "round":
            vals = each()
            d = vals[1] if len(vals) > 1 else "0"
            # The inner ROUND clears float noise first, exactly as the app does (84.45 stored as 84.4499999...).
            return f"ROUND(ROUND({vals[0]},{int(d) + 6 if d.lstrip('-').isdigit() else f'({d})+6'}),{d})"
        # ROUND(...,9) clears float noise first, exactly as the app does.
        if name == "floor":
            return f"INT(ROUND({each()[0]},9))"
        if name == "ceil":
            return f"-INT(-ROUND({each()[0]},9))"
        if name == "clip":
            x, lo, hi = each()
            return f"MIN(MAX({x},{lo}),{hi})"
        if name == "where":
            if len(args) != 3:
                raise Unsupported("where() with the wrong number of values")
            a, b = (self.ex(x, row, on_calc)[0] for x in args[1:])
            return f"IF({self.cond(args[0], row, on_calc)},{a},{b})"
        if name in ("class_mean", "class_max"):
            if len(args) != 1 or not isinstance(args[0], ast.Name):
                raise Unsupported(f"{name} of an expression")
            rng = self.col_range_of(args[0].id, on_calc)
            # SUM/ROWS (not AVERAGE) so a blank uploaded score counts as 0, as in the app.
            return f"(SUM({rng})/ROWS({rng}))" if name == "class_mean" else f"MAX({rng})"
        if name == "drop_lowest":
            items = args[1:]
            if not all(isinstance(a, ast.Name) and self.loc.get(a.id, ("",))[0] == "col" for a in items):
                raise Unsupported("drop_lowest of expressions")
            idx = [self.loc[a.id][1] for a in items]
            if idx != list(range(idx[0], idx[0] + len(idx))):
                raise Unsupported("drop_lowest items that are not side by side")
            first = self.col_ref(idx[0], row, on_calc)
            last = self.col_ref(idx[-1], row, on_calc)
            rng = f"{first}:{last}"
            k_node = args[0]
            if isinstance(k_node, ast.Constant):
                k = int(k_node.value)
                if k == 0:
                    return f"ROUND(SUM({rng}),9)"
                return f"ROUND(SUM({rng})-SUMPRODUCT(SMALL({rng},{{{','.join(str(i) for i in range(1, k + 1))}}})),9)"
            k, _ = self.ex(k_node, row, on_calc)
            return f'ROUND(SUM({rng})-IF({k}=0,0,SUMPRODUCT(SMALL({rng},ROW(INDIRECT("1:"&{k}))))),9)'
        raise Unsupported(name)


def _names_in_order(expr) -> list[str]:
    """Variable names in the order they appear in the formula line (function names skipped)."""
    seen: list[str] = []

    class V(ast.NodeVisitor):
        def visit_Call(self, node):
            for a in node.args:
                self.visit(a)

        def visit_Name(self, node):
            if node.id not in seen:
                seen.append(node.id)

    V().visit(expr)
    return seen


def _sheet_title(text: str, taken: set[str]) -> str:
    """A valid, unique Excel sheet name (31 characters, none of []:*?/\\)."""
    base = re.sub(r"[\[\]:*?/\\]", "_", text).strip().strip("'") or "Sheet"
    if base.lower().endswith(".csv"):
        base = base[:-4]
    base = base[:31]
    title, i = base, 2
    while title.lower() in taken or title.lower() == "history":
        suffix = f" ({i})"
        title, i = base[:31 - len(suffix)] + suffix, i + 1
    taken.add(title.lower())
    return title


def _q(sheet: str) -> str:
    return "'" + sheet.replace("'", "''") + "'"


_TEXT_COLUMNS = {"first name", "last name", "name", "student name", "sid", "student id", "email", "username",
                 "user name", "student number", "id", "section"}


def build_report(ds: ge.Dataset, res: ge.FormulaResult, formula: str, decimals: int, sort_by: str,
                 info: list[tuple[str, str]], sources: list[dict]) -> bytes:
    """Exported Grades | one sheet per formula line | the uploaded files as they are | Settings & log.

    `sources`: [{"name": original file name, "data": bytes, "label": "Gradescope" or "iClicker"}].
    Every number outside the uploaded-file sheets is a reference or a formula (plus typed Settings)."""
    n = len(ds.students)
    lines = formula.replace("\r\n", "\n").split("\n")
    out = io.BytesIO()
    wb = xlsxwriter.Workbook(out, {"in_memory": True, "nan_inf_to_errors": True})
    # Plain styling: bold headers with a rule under them, no fills.
    bold = wb.add_format({"bold": True, "bottom": 1, "text_wrap": True, "valign": "top"})
    head_in = bold
    head_res = bold
    section = wb.add_format({"bold": True})
    title_fmt = wb.add_format({"bold": True})
    blank_fill = wb.add_format({"italic": True, "font_color": "#808080"})   # blank in the upload, counted as 0
    res_fmt = wb.add_format({"bold": True})
    rounded = wb.add_format({"num_format": "0." + "0" * decimals if decimals else "0"})
    wrap = wb.add_format({"text_wrap": True, "valign": "top"})
    mono = wb.add_format({"font_name": "Consolas"})

    taken: set[str] = set()
    ws_final = wb.add_worksheet(_sheet_title("Exported Grades", taken))
    counts: dict[str, int] = {}
    for step in res.steps:
        counts[step["name"]] = counts.get(step["name"], 0) + 1
    var_sheets = {}
    for i, step in enumerate(res.steps):
        if np.ndim(step["value"]) != 0:
            label = step["name"] if counts[step["name"]] == 1 else f"{step['name']} (line {step['line']})"
            var_sheets[i] = wb.add_worksheet(_sheet_title(label, taken))
    raw_sheets = []
    for src in sources:
        raw_sheets.append(wb.add_worksheet(_sheet_title(src["name"], taken)))
    log_title = _sheet_title("Settings & log", taken)
    ws_log = wb.add_worksheet(log_title)
    Q_LOG = _q(log_title)

    tr = _Translator(n)
    id_cols = list(ds.students.columns)
    students = ds.students.astype(object).where(ds.students.notna(), None)
    emails = [str(e) for e in ds.students["Email"]]

    # ---------- The uploaded files, exactly as uploaded ----------
    raw_info = {}   # label -> {"sheet": quoted name, "cols": {header: index}, "rows": {email: excel row}}
    for src, ws in zip(sources, raw_sheets):
        df = ge._read_text_csv(src["data"])
        score_cols = {it.column for it in ds.items.values() if it.source == src["label"]}
        ws.write_row(0, 0, list(df.columns), bold)
        for c_i, col in enumerate(df.columns):
            text_col = col.strip().lower() in _TEXT_COLUMNS
            for r_i, v in enumerate(df[col].tolist()):
                if v is None or (isinstance(v, float) and math.isnan(v)):
                    continue
                s = str(v)
                num = None
                if not text_col:
                    try:
                        num = float(s.strip().rstrip("%").replace(",", ""))
                    except ValueError:
                        num = None
                # numbers stay numbers; IDs like 012345678 (leading zero) stay text
                if num is not None and math.isfinite(num) and (col in score_cols or not re.match(r"0\d", s.strip())):
                    ws.write_number(r_i + 1, c_i, num)
                else:
                    ws.write_string(r_i + 1, c_i, s)
            ws.set_column(c_i, c_i, 24 if col == "Email" else 14)
        ws.freeze_panes(1, 0)
        rows = {}
        if "Email" in df.columns:
            for r_i, e in enumerate(df["Email"].tolist()):
                key = str(e).strip().lower() if isinstance(e, str) else None
                if key and key not in rows:
                    rows[key] = r_i + 2
        raw_info[src["label"]] = {"sheet": _q(ws.get_name()), "cols": {c: i for i, c in enumerate(df.columns)},
                                  "rows": rows}

    def raw_ref(label: str, column: str, r: int) -> str | None:
        info_ = raw_info.get(label)
        if not info_ or column not in info_["cols"] or emails[r] not in info_["rows"]:
            return None
        return f"{info_['sheet']}!{xl_col_to_name(info_['cols'][column])}{info_['rows'][emails[r]]}"

    def ident_ref(c: str, r: int) -> str | None:
        for label in ("Gradescope", "iClicker"):
            col = c if label == "Gradescope" else {"First Name": "Student Name", "iClicker Student ID": "Student ID",
                                                    "iClicker Student Name": "Student Name",
                                                    "iClicker Name": "Name"}.get(c, c)
            ref = raw_ref(label, col, r)
            if ref:
                return ref
        return None

    def write_ident(ws, row, col, c, r):
        v = students.iloc[r][c]
        ref = ident_ref(c, r)
        if ref and v is not None:
            ws.write_formula(row, col, f"={ref}", None, str(v))
        elif v is not None:
            ws.write_string(row, col, str(v))

    # Whole-column ranges of uploaded scores, for class_mean / class_max on Settings (only when the file's rows
    # are exactly the roster in order, so the range covers the same students as the app).
    for v in res.inputs_used:
        item = ds.items[v]
        info_ = raw_info.get(item.source)
        if info_ and item.column in info_["cols"] and \
                [info_["rows"].get(e) for e in emails] == list(range(2, n + 2)):
            letter = xl_col_to_name(info_["cols"][item.column])
            tr.ranges[v] = f"{info_['sheet']}!${letter}$2:${letter}${n + 1}"

    name_cols = [c for c in ("Last Name", "First Name", "Email") if c in id_cols] or id_cols[:1]

    # ---------- Settings & log: settings first (scalars), log below ----------
    scalar_steps = [s for s in res.steps if np.ndim(s["value"]) == 0]
    ws_log.write_string(0, 0, "Settings", section)
    ws_log.write_row(1, 0, ["Name", "Value", "Line", "Formula"], bold)
    set_row = 2
    if not scalar_steps:
        ws_log.write_string(2, 0, "(none: the formula has no single-number settings)")
        set_row = 3

    current: dict[str, tuple] = {}     # name -> ("sheet", quoted sheet, col) | ("scalar", ref)
    current_val: dict[str, object] = {}
    values_only: list[str] = []
    defined: set[str] = set()
    first_row = 3                      # Excel row of the first student on a variable sheet

    for i, step in enumerate(res.steps):
        name, line, value, expr = step["name"], step["line"], step["value"], step["expr"]
        shown = f"{name} = {ast.unparse(expr)}"
        if np.ndim(value) == 0:
            tr.loc = {k: v for k, v in current.items() if v[0] == "scalar"}
            ws_log.write_string(set_row, 0, name)
            ws_log.write_number(set_row, 2, line)
            ws_log.write_string(set_row, 3, shown, mono)
            try:
                if isinstance(expr, ast.Constant) or (isinstance(expr, ast.UnaryOp)
                                                      and isinstance(expr.operand, ast.Constant)):
                    ws_log.write_number(set_row, 1, float(value))
                else:
                    text, _ = tr.ex(expr, None, on_calc=False)
                    ws_log.write_formula(set_row, 1, "=" + text, None, _cached(value))
            except Unsupported:
                _write_value(ws_log, set_row, 1, value)
                values_only.append(f"{name} (line {line})")
            ref = f"{Q_LOG}!$B${set_row + 1}"
            if counts[name] == 1 and _is_valid_defined_name(name) and name.lower() not in defined:
                wb.define_name(name, "=" + ref)
                defined.add(name.lower())
                ref = name
            current[name] = ("scalar", ref)
            current_val[name] = value
            set_row += 1
            continue

        ws = var_sheets[i]
        sheet_q = _q(ws.get_name())
        used = [u for u in _names_in_order(expr) if current.get(u, ("sheet",))[0] != "scalar"]
        ws.write_string(0, 0, f"Line {line}:  {shown}", title_fmt)
        col = 0
        for c in name_cols:
            ws.write(1, col, c, bold)
            for r in range(n):
                write_ident(ws, 2 + r, col, c, r)
            ws.set_column(col, col, 24 if c == "Email" else 14)
            col += 1
        tr.loc = {k: v for k, v in current.items() if v[0] == "scalar"}
        for u in used:
            if u in current:              # an earlier line's result: link to its sheet
                _, src_q, src_col, src_line = current[u]
                label = u if counts[u] == 1 else f"{u} (line {src_line})"
                ws.write(1, col, label, head_res)
                ws.write_comment(1, col, f"From sheet {src_q}")
                vals = ge._as_array(current_val[u], n)
                for r in range(n):
                    ws.write_formula(2 + r, col, f"={src_q}!{xl_col_to_name(src_col)}{first_row + r}",
                                     None, _cached(vals[r]))
            else:                         # an uploaded score: link to the uploaded file's sheet
                item = ds.items[u]
                ws.write(1, col, u, head_in)
                note = f"From {item.source} file, column: {item.column}"
                if item.max_points is not None:
                    note += f"\nMax points: {_num(item.max_points)}"
                ws.write_comment(1, col, note + "\nGrey italic: blank in the upload, counted as 0.", {"x_scale": 2})
                raw = ds.scores[u].to_numpy(dtype=float)
                for r in range(n):
                    ref = raw_ref(item.source, item.column, r)
                    fmt = blank_fill if np.isnan(raw[r]) else None
                    cached = 0 if np.isnan(raw[r]) else raw[r]
                    if ref:
                        # +0 shows a blank upload cell as 0, like the app does
                        ws.write_formula(2 + r, col, f"={ref}+0" if np.isnan(raw[r]) else f"={ref}", fmt, cached)
                    else:
                        ws.write_number(2 + r, col, 0, blank_fill)
            ws.set_column(col, col, 13)
            tr.loc[u] = ("col", col)
            col += 1
        res_col = col
        ws.write(1, res_col, name, head_res)
        tr.base = first_row
        try:
            texts = [tr.ex(expr, r, on_calc=True)[0] for r in range(n)]
            for r in range(n):
                ws.write_formula(2 + r, res_col, "=" + texts[r], res_fmt, _cached(value[r]))
        except Unsupported as why:
            for r in range(n):
                _write_value(ws, 2 + r, res_col, value[r], res_fmt)
            ws.write_comment(1, res_col, f"Values only: no Excel formula for {why}.")
            values_only.append(f"{name} (line {line})")
        ws.set_column(res_col, res_col, 14)
        col += 1
        drops = [d for d in res.drops if d["target"] == name and d["line"] == line]
        for k, d in enumerate(drops, start=1):
            ws.write(1, col, "Dropped" if len(drops) == 1 else f"Dropped ({k})", bold)
            for r in range(n):
                ws.write_string(2 + r, col, ", ".join(d["dropped"][r]) or "(none)")
            ws.set_column(col, col, 60)
            col += 1
        ws.set_row(1, 45)
        ws.freeze_panes(2, len(name_cols))
        current[name] = ("sheet", sheet_q, res_col, line)
        current_val[name] = value
        letter = xl_col_to_name(res_col)
        tr.ranges[name] = f"{sheet_q}!${letter}${first_row}:${letter}${first_row + n - 1}"

    # ---------- Exported Grades: the app's results as fixed values, in the uploaded order ----------
    export = res.export or [s["name"] for s in res.steps if np.ndim(s["value"]) != 0]
    export = list(dict.fromkeys(export))
    final_vals = {nm: (res.values[nm] if nm in res.values else ds.scores[nm].fillna(0).to_numpy(dtype=float))
                  for nm in export}
    has_final = sort_by in export and n > 0
    headers = id_cols + export + (["Curved Grade", "Letter Grade"] if has_final else [])
    ws_final.write_row(0, 0, headers, bold)
    for r in range(n):
        for c_i, c in enumerate(id_cols):
            v = students.iloc[r][c]
            if v is not None:
                ws_final.write_string(r + 1, c_i, str(v))
        for j, nm in enumerate(export, start=len(id_cols)):
            val = float(ge._as_array(final_vals[nm], n)[r])
            _write_value(ws_final, r + 1, j, ge._round_half_up(np.array([val]), decimals)[0], rounded)
    for c_i, c in enumerate(headers):
        ws_final.set_column(c_i, c_i, 24 if c == "Email" else max(12, min(len(c) + 2, 30)))
    ws_final.freeze_panes(1, 0)
    ws_final.autofilter(0, 0, max(n, 1), len(headers) - 1)

    if has_final:
        _curve_and_letters(wb, ws_final, n, headers, len(id_cols) + export.index(sort_by), sort_by,
                           ge._round_half_up(np.asarray(ge._as_array(final_vals[sort_by], n), dtype=float),
                                             decimals),
                           decimals, defined, rounded, bold, section)

    # ---------- Log (below the settings) ----------
    row = set_row + 2

    def block(title, pairs):
        nonlocal row
        ws_log.write_string(row, 0, title, section)
        row += 1
        for k, v in pairs:
            ws_log.write_string(row, 0, str(k), wrap)
            ws_log.merge_range(row, 1, row, 3, str(v), wrap)
            ws_log.set_row(row, 15 * max(1, math.ceil(len(str(v)) / 110)))
            row += 1
        row += 1

    block("About this report", info)
    sheets_desc = [("Exported Grades", "The app's results (the export(...) columns), rounded, in the order of the "
                                       f"uploaded file, as fixed values. Curved Grade and Letter Grade are "
                                       f"formulas from {sort_by}, the power curve and the letter scale on the right "
                                       "(both editable), with stats and histograms of the raw and curved grade, "
                                       "and the average GPA.")]
    for i, ws in var_sheets.items():
        sheets_desc.append((ws.get_name(), f"How line {res.steps[i]['line']} is calculated for every student."))
    for src, ws in zip(sources, raw_sheets):
        sheets_desc.append((ws.get_name(), f"The uploaded {src['label']} file ({src['name']}), unchanged."))
    sheets_desc.append((log_title, "Settings (change one and the workbook recalculates), and this log."))
    block("Sheets", sheets_desc)
    block("Rules", [
        ("By reference", "Every number on the calculation sheets is a formula that refers back to the uploaded-file "
                         "sheets, to earlier calculation sheets or to Settings. Click a cell to see where it comes "
                         "from. Exported Grades holds the app's results as fixed values, so editing the calculation "
                         "sheets does not change it."),
        ("Blank scores", "Blank in the uploaded file and counted as 0 (grey italic on the calculation sheets)."),
        ("Rounding", f"Exported Grades is rounded to {decimals} decimal places (.5 rounds up). "
                     "The calculation sheets are not rounded."),
    ])
    used_funcs = sorted({x.func.id for s in res.steps for x in ast.walk(s["expr"])
                         if isinstance(x, ast.Call) and isinstance(x.func, ast.Name)})
    docs = {sig.split("(")[0].split(" ")[0]: (sig, doc) for sig, doc in ge.FUNCTION_DOCS.items()}
    for sig, doc in ge.FUNCTION_DOCS.items():
        for part in sig.split(" / "):
            docs[part.split("(")[0]] = (sig, doc)
    block("Functions used", [(docs[f][0], docs[f][1]) for f in used_funcs if f in docs] or [("(none)", "")])
    notes = [("Warning", w) for w in res.warnings]
    if values_only:
        notes.append(("Values only", "These results are numbers, not formulas: " + ", ".join(values_only)))
    if notes:
        block("Notes", notes)
    ws_log.write_string(row, 0, "Formula (line numbers match the app)", section)
    row += 1
    for i, text in enumerate(lines[:-1] if lines and lines[-1] == "" else lines, start=1):
        ws_log.write_number(row, 0, i)
        if text:
            ws_log.merge_range(row, 1, row, 3, text, mono)
        row += 1
    ws_log.set_column(0, 0, 30)
    ws_log.set_column(1, 1, 16)
    ws_log.set_column(2, 2, 8)
    ws_log.set_column(3, 3, 90)

    wb.close()
    return out.getvalue()


# Letter-grade scale the Exported Grades sheet starts with (Purdue's grade points; cutoffs are editable).
DEFAULT_SCALE = [("A+", 97, 4.0), ("A", 93, 4.0), ("A-", 90, 3.7), ("B+", 87, 3.3), ("B", 83, 3.0),
                 ("B-", 80, 2.7), ("C+", 77, 2.3), ("C", 73, 2.0), ("C-", 70, 1.7), ("D+", 67, 1.3),
                 ("D", 63, 1.0), ("D-", 60, 0.7), ("F", 0, 0.0)]
SPARE_SCALE_ROWS = 5


def letter_for(score: float, scale=DEFAULT_SCALE):
    """The letter whose minimum is the highest one at or below the score ('' if none)."""
    best = None
    for letter, minimum, points in scale:
        if score >= minimum and (best is None or minimum > best[1]):
            best = (letter, minimum, points)
    return best


def power_curve(raw, exponent=1.0, full=100.0, decimals=2):
    """Curved = Full × (Raw ÷ Full) ^ Exponent (negative raw counts as 0), rounded like the sheet."""
    raw = np.asarray(raw, dtype=float)
    return ge._round_half_up(full * (np.maximum(raw, 0) / full) ** exponent, decimals)


def _curve_and_letters(wb, ws, n, headers, final_idx, final_name, final_vals, decimals, defined,
                       rounded, bold, section):
    """Curved Grade and Letter Grade columns, plus an editable power curve, letter scale, stats and charts."""
    name = ws.get_name()
    q = _q(name)
    # Editable cells: light blue fill with a thin border.
    edit_style = {"bg_color": "#DDEBF7", "border": 1, "border_color": "#BFBFBF"}
    edit = wb.add_format(edit_style)
    edit_num = wb.add_format({**edit_style, "num_format": "0.0"})
    edit_exp = wb.add_format({**edit_style, "num_format": "0.00"})
    two = wb.add_format({"num_format": "0.00"})
    pct = wb.add_format({"num_format": "0%"})
    fcol = xl_col_to_name(final_idx)
    ccol_i, lcol_i = len(headers) - 2, len(headers) - 1
    ccol, lcol = xl_col_to_name(ccol_i), xl_col_to_name(lcol_i)
    raw_rng = f"${fcol}$2:${fcol}${n + 1}"
    curved_rng = f"${ccol}$2:${ccol}${n + 1}"
    letter_rng = f"${lcol}$2:${lcol}${n + 1}"
    sc = len(headers) + 1                       # first column of the side panel
    B = xl_col_to_name(sc + 1)

    def name_or_ref(wanted, ref):
        if wanted.lower() in defined:
            return ref
        wb.define_name(wanted, f"={q}!{ref}")
        defined.add(wanted.lower())
        return wanted

    raw = np.asarray(final_vals, dtype=float)
    curved = power_curve(raw, 1.0, 100.0, decimals)          # the defaults: no change
    cached_letters = []
    for v in curved:
        hit = letter_for(v) if np.isfinite(v) else None
        cached_letters.append(hit[0] if hit else "")
    fin_raw, fin_cur = raw[np.isfinite(raw)], curved[np.isfinite(curved)]
    lo = int(math.floor(fin_raw.min() / 5) * 5) if fin_raw.size else 0
    edges = list(range(max(0, min(lo, 95)), 100, 5))
    chart_col = sc + 9                          # charts sit right of the letter scale
    CHART_ROWS = 16                             # a 300 px chart covers about 16 rows

    def stats_block(top_row, title, rng, vals):
        """Stats in the first two columns, histogram counts beside them; returns the next free row."""
        ws.write_string(top_row, sc, title, section)
        rows = [("Average", f"AVERAGE({rng})", vals.mean() if vals.size else 0, two),
                ("Median", f"MEDIAN({rng})", float(np.median(vals)) if vals.size else 0, two),
                ("Std dev", f"STDEVP({rng})", float(np.std(vals)) if vals.size else 0, two),
                ("Lowest", f"MIN({rng})", vals.min() if vals.size else 0, two),
                ("Highest", f"MAX({rng})", vals.max() if vals.size else 0, two),
                ("Students", f"COUNT({rng})", len(vals), None)]
        for i, (label, f, cv, fmt) in enumerate(rows, start=1):
            ws.write_string(top_row + i, sc, label, bold)
            ws.write_formula(top_row + i, sc + 1, "=" + f, fmt, float(cv))
        ws.write_row(top_row, sc + 3, ["Score range", "Count"], bold)
        for i, e in enumerate(edges):
            r = top_row + 1 + i
            if i == len(edges) - 1:
                label, f, cnt = f"{e}+", f'=COUNTIFS({rng},">="&{e})', int((vals >= e).sum())
            elif i == 0:
                label, f, cnt = f"below {e + 5}", f'=COUNTIFS({rng},"<"&{e + 5})', int((vals < e + 5).sum())
            else:
                label = f"{e}–{e + 5}"
                f = f'=COUNTIFS({rng},">="&{e},{rng},"<"&{e + 5})'
                cnt = int(((vals >= e) & (vals < e + 5)).sum())
            ws.write_string(r, sc + 3, label)
            ws.write_formula(r, sc + 4, f, None, cnt)
        ch = wb.add_chart({"type": "column"})
        ch.add_series({"name": "Students", "categories": [name, top_row + 1, sc + 3, top_row + len(edges), sc + 3],
                       "values": [name, top_row + 1, sc + 4, top_row + len(edges), sc + 4],
                       "fill": {"color": "#4472C4"}, "border": {"none": True}, "gap": 50})
        ch.set_title({"name": title.replace("Stats of", "Distribution of"), "name_font": {"size": 12}})
        ch.set_legend({"none": True})
        ch.set_x_axis({"name": "Score range"})
        ch.set_y_axis({"name": "Students", "major_gridlines": {"visible": True, "line": {"color": "#E0E0E0"}}})
        ch.set_size({"width": 560, "height": 300})
        ws.insert_chart(top_row, chart_col, ch)
        return top_row + max(len(rows) + 1, len(edges) + 1, CHART_ROWS) + 1

    # --- 1. Stats of the raw grade, with its histogram ---
    nxt = stats_block(0, f"Stats of {final_name}", raw_rng, fin_raw)

    # --- 2. Curve (left) and letter scale (right), side by side ---
    top = nxt
    ws.write_string(top, sc, "Curve", section)
    ws.write_string(top + 1, sc, "Exponent", bold)
    ws.write_number(top + 1, sc + 1, 1, edit_exp)
    ws.write_string(top + 2, sc, "Full score", bold)
    ws.write_number(top + 2, sc + 1, 100, edit)
    exp_ = name_or_ref("Curve_Exponent", f"${B}${top + 2}")
    full = name_or_ref("Curve_Full_Score", f"${B}${top + 3}")
    wrap_note = wb.add_format({"italic": True, "font_color": "#666666", "text_wrap": True, "valign": "top"})
    ws.merge_range(top + 4, sc, top + 9, sc + 1,
                   f"Curved Grade = Full score × ({final_name} ÷ Full score) ^ Exponent. "
                   "An exponent below 1 raises grades (e.g. 0.9); 1 leaves them unchanged.", wrap_note)

    ls = sc + 3                                 # letter scale columns
    LS = xl_col_to_name(ls)
    ws.write_string(top, ls, "Letter scale", section)
    ws.write_row(top + 1, ls, ["Letter", "Minimum", "Grade points", "Count", "Share"], bold)
    first, last = top + 2, top + 1 + len(DEFAULT_SCALE) + SPARE_SCALE_ROWS
    L, M, P, S = (f"${xl_col_to_name(ls + k)}${first + 1}:${xl_col_to_name(ls + k)}${last + 1}" for k in range(4))
    letters = name_or_ref("Scale_Letters", L)
    mins = name_or_ref("Scale_Minimum", M)
    points = name_or_ref("Scale_Points", P)
    for i in range(len(DEFAULT_SCALE) + SPARE_SCALE_ROWS):
        r = first + i
        if i < len(DEFAULT_SCALE):
            letter, minimum, gp = DEFAULT_SCALE[i]
            ws.write_string(r, ls, letter, edit)
            ws.write_number(r, ls + 1, minimum, edit_num)
            ws.write_number(r, ls + 2, gp, edit_num)
            count = cached_letters.count(letter)
        else:
            for k in range(3):
                ws.write_blank(r, ls + k, None, edit)
            count = ""
        cell = f"{LS}{r + 1}"
        # SUMPRODUCT(--(range=cell)) counts exact matches (COUNTIF would treat * and ? in a letter as wildcards)
        ws.write_formula(r, ls + 3, f'=IF({cell}="","",SUMPRODUCT(--({letter_rng}={cell})))', None, count)
        share = (count / n) if count != "" and n else ""
        ws.write_formula(r, ls + 4, f'=IF({cell}="","",{xl_col_to_name(ls + 3)}{r + 1}/COUNT({curved_rng}))',
                         pct, share)
    nxt = last + 2

    # --- Curved Grade and Letter Grade columns ---
    for r in range(n):
        row = r + 2
        v = curved[r]
        ws.write_formula(r + 1, ccol_i,
                         f'=IF(ISNUMBER({fcol}{row}),ROUND({full}*(MAX({fcol}{row},0)/{full})^{exp_},{decimals}),"")',
                         rounded, float(v) if np.isfinite(v) else "")
        ws.write_formula(r + 1, lcol_i,
                         f'=IF(ISNUMBER({ccol}{row}),IFERROR(INDEX({letters},MATCH(SUMPRODUCT(MAX(({mins}<={ccol}{row})'
                         f'*({mins}<>"")*{mins})),{mins},0)),""),"")', None, cached_letters[r])

    # --- 3. Stats of the curved grade, with its histogram, and the average GPA ---
    cur_top = nxt
    stats_block(cur_top, "Stats of Curved Grade", curved_rng, fin_cur)
    gpa = (sum(letter_for(v)[2] for v in fin_cur if letter_for(v)) / len(fin_cur)) if fin_cur.size else 0
    ws.write_string(cur_top + 8, sc, "Average GPA", bold)
    ws.write_formula(cur_top + 8, sc + 1, f'=IFERROR(SUMPRODUCT({S},{points})/COUNT({curved_rng}),"")', two, float(gpa))

    for k, w in enumerate([14, 10, 2, 12, 10, 12, 8, 8, 2]):
        ws.set_column(sc + k, sc + k, w)


def _cached(v) -> float | str:
    v = float(v)
    return v if math.isfinite(v) else "#DIV/0!"


def _write_value(ws, row, col, v, fmt=None):
    v = float(v)
    if math.isfinite(v):
        ws.write_number(row, col, v, fmt)
    else:
        ws.write_string(row, col, "#DIV/0!")
