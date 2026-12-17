"""Randomised tests: many generated formulas on many generated classes.

1. The engine agrees with a separate, deliberately simple per-student reference calculation.
2. The Excel report, recalculated by LibreOffice from its formulas alone, agrees with the engine.
"""
import ast
import io
import math
import os
import random
import shutil
import subprocess
from decimal import ROUND_HALF_UP, Decimal

import numpy as np
import openpyxl
import pytest

import excel_report as xr
import grade_engine as ge

SEEDS = range(int(os.environ.get("FUZZ_SEEDS", 40)))


# ---------- random classes ----------
def random_class(rng: random.Random):
    n = rng.randint(1, 25)
    k = rng.randint(2, 7)
    head = ["First Name", "Last Name", "SID", "Email"]
    cols = []
    for j in range(k):
        name = rng.choice(["Quiz", "Exam", "HW", "Lab"]) + f" {j + 1}"
        cols += [name, f"{name} - Max Points"]
    lines = [",".join(head + cols)]
    for i in range(n):
        row = [f"F{i}", f"L{i}", f"{rng.randint(0, 99999999):09d}", f"s{i}@example.edu"]
        for j in range(k):
            mp = rng.choice([10, 20, 100])
            score = "" if rng.random() < 0.15 else str(round(rng.uniform(0, mp), rng.choice([0, 1, 2])))
            row += [score, str(mp)]
        lines.append(",".join(row))
    data = ("\n".join(lines) + "\n").encode()
    return data, ge.build_dataset(ge.load_gradescope(data))


# ---------- random formulas ----------
class Gen:
    def __init__(self, rng, names):
        self.rng, self.names = rng, list(names)

    def name(self):
        return self.rng.choice(self.names)

    def num(self):
        return str(self.rng.choice([0, 1, 2, 3, 0.5, 1.5, 10, 100, 0.25, 7]))

    def expr(self, depth=0):
        r = self.rng.random()
        if depth > 2 or r < 0.25:
            return self.name() if self.rng.random() < 0.7 else self.num()
        e = lambda: self.expr(depth + 1)  # noqa: E731
        choice = self.rng.choice(["add", "sub", "mul", "div", "neg", "pow", "mod", "fdiv", "max", "min", "sum",
                                  "mean", "round", "abs", "floor", "ceil", "clip", "where", "drop", "cmp",
                                  "class"])
        if choice == "add":
            return f"({e()} + {e()})"
        if choice == "sub":
            return f"({e()} - {e()})"
        if choice == "mul":
            return f"({e()} * {e()})"
        if choice == "div":
            return f"({e()} / (abs({e()}) + 1))"
        if choice == "neg":
            return f"-{e()}"
        if choice == "pow":
            return f"abs({e()}) ** {self.rng.choice([2, 0.5, 3])}"
        if choice == "mod":
            return f"({e()} % {self.rng.choice([3, 7, 10])})"
        if choice == "fdiv":
            return f"({e()} // {self.rng.choice([3, 7, 10])})"
        if choice in ("max", "min", "sum", "mean"):
            return f"{choice}({', '.join(e() for _ in range(self.rng.randint(1, 4)))})"
        if choice == "round":
            return f"round({e()}, {self.rng.choice([0, 1, 2])})"
        if choice in ("abs", "floor", "ceil"):
            return f"{choice}({e()})"
        if choice == "clip":
            return f"clip({e()}, {self.rng.choice([0, 5])}, {self.rng.choice([50, 90])})"
        if choice == "where":
            return f"where({self.cond(depth + 1)}, {e()}, {e()})"
        if choice == "drop":
            items = self.rng.sample(self.names, k=min(len(self.names), self.rng.randint(2, 5)))
            return f"drop_lowest({self.rng.randint(0, len(items) - 1)}, {', '.join(items)})"
        if choice == "cmp":
            return self.cond(depth + 1)
        return f"{self.rng.choice(['class_mean', 'class_max'])}({self.name()})"

    def cond(self, depth):
        op = self.rng.choice([">", ">=", "<", "<=", "==", "!="])
        c = f"({self.expr(depth + 1)} {op} {self.expr(depth + 1)})"
        if self.rng.random() < 0.3:
            c = f"({c} {self.rng.choice(['&', '|'])} ({self.name()} > {self.num()}))"
        return c


def random_formula(rng, ds):
    names = list(ds.items)
    lines, made = [], []
    if rng.random() < 0.5:
        lines.append(f"K = {rng.randint(0, 2)}")
    for i in range(rng.randint(2, 6)):
        g = Gen(rng, names + made)
        lines.append(f"V{i} = {g.expr()}")
        made.append(f"V{i}")
    if any(line.startswith("K =") for line in lines):
        g = Gen(rng, names)
        items = rng.sample(names, k=min(len(names), 3))
        if len(items) >= 3:
            lines.append(f"D = drop_lowest(K, {', '.join(items)})")
    return "\n".join(lines) + "\n"


# ---------- an independent, per-student reference ----------
def ref_round(x, d=0):
    if not math.isfinite(x):
        return x
    # Like Excel: first to 15 significant digits (so 37.874999999999996 counts as 37.875), then half away from 0.
    return float(Decimal(format(x, ".15g")).quantize(Decimal(1).scaleb(-int(d)), rounding=ROUND_HALF_UP))


def reference(formula, ds):
    n = len(ds.students)
    inputs = {v: [0.0 if math.isnan(x) else float(x) for x in ds.scores[v]] for v in ds.items}
    env = {}
    tree = ast.parse(formula)
    for stmt in tree.body:
        name = stmt.targets[0].id
        uses_class = any(isinstance(x, ast.Call) and x.func.id.startswith("class_") for x in ast.walk(stmt.value))
        per_student = [_ref_eval(stmt.value, r, inputs, env) for r in range(n)]
        scalar = not any(isinstance(x, ast.Name) and (x.id in inputs or (x.id in env and isinstance(env[x.id], list)))
                         for x in ast.walk(stmt.value) if not _inside_class(stmt.value, x)) and not uses_class
        env[name] = per_student[0] if scalar and n else per_student
    return env


def _inside_class(root, node):
    for x in ast.walk(root):
        if isinstance(x, ast.Call) and isinstance(x.func, ast.Name) and x.func.id.startswith("class_"):
            if node in list(ast.walk(x)):
                return True
    return False


def _ref_eval(node, r, inputs, env):
    ev = lambda x: _ref_eval(x, r, inputs, env)  # noqa: E731
    if isinstance(node, ast.Constant):
        return float(node.value)
    if isinstance(node, ast.Name):
        v = env.get(node.id, inputs.get(node.id))
        return v[r] if isinstance(v, list) else v
    if isinstance(node, ast.UnaryOp):
        return -ev(node.operand)
    if isinstance(node, ast.BinOp):
        a, b = ev(node.left), ev(node.right)
        t = type(node.op)
        if t is ast.Add:
            return a + b
        if t is ast.Sub:
            return a - b
        if t is ast.Mult:
            return a * b
        if t is ast.Div:
            return a / b
        if t is ast.Pow:
            return a ** b
        if t is ast.Mod:
            return a - b * math.floor(a / b)
        if t is ast.FloorDiv:
            return float(math.floor(round(a / b, 9)))
        if t is ast.BitAnd:
            return 1.0 if (a != 0 and b != 0) else 0.0
        if t is ast.BitOr:
            return 1.0 if (a != 0 or b != 0) else 0.0
    if isinstance(node, ast.Compare):
        ops = {ast.Gt: lambda a, b: a > b, ast.GtE: lambda a, b: a >= b, ast.Lt: lambda a, b: a < b,
               ast.LtE: lambda a, b: a <= b, ast.Eq: lambda a, b: a == b, ast.NotEq: lambda a, b: a != b}
        left, ok = ev(node.left), True
        for op, comp in zip(node.ops, node.comparators):
            right = ev(comp)
            ok = ok and ops[type(op)](left, right)
            left = right
        return 1.0 if ok else 0.0
    if isinstance(node, ast.Call):
        f = node.func.id
        if f in ("class_mean", "class_max"):
            col = env.get(node.args[0].id, inputs.get(node.args[0].id))
            col = col if isinstance(col, list) else [col]
            return sum(col) / len(col) if f == "class_mean" else max(col)
        args = [ev(a) for a in node.args]
        if f == "max":
            return max(args)
        if f == "min":
            return min(args)
        if f == "sum":
            return float(sum(args))
        if f == "mean":
            return sum(args) / len(args)
        if f == "round":
            return ref_round(args[0], args[1] if len(args) > 1 else 0)
        if f == "abs":
            return abs(args[0])
        if f == "floor":
            return float(math.floor(round(args[0], 9)))
        if f == "ceil":
            return float(math.ceil(round(args[0], 9)))
        if f == "clip":
            return min(max(args[0], args[1]), args[2])
        if f == "where":
            return args[1] if args[0] != 0 else args[2]
        if f == "drop_lowest":
            k, items = int(args[0]), sorted(args[1:])
            return round(float(sum(items[k:])), 9)
    raise AssertionError(ast.dump(node))


def _close(a, b):
    if isinstance(a, float) and isinstance(b, float) and (math.isnan(a) or math.isinf(a)):
        return math.isnan(b) if math.isnan(a) else a == b
    return math.isclose(a, b, rel_tol=1e-9, abs_tol=1e-9)


@pytest.mark.parametrize("seed", SEEDS)
def test_engine_matches_independent_reference(seed):
    rng = random.Random(seed)
    for _ in range(5):
        _, ds = random_class(rng)
        formula = random_formula(rng, ds)
        res = ge.run_formula(formula, ge.formula_inputs(ds), len(ds.students))
        ref = reference(formula, ds)
        if any(np.nanmax(np.abs(np.atleast_1d(v)), initial=0) > 1e8 for v in res.values.values()):
            continue                            # huge numbers lose digits whatever order they are added in
        for name, value in res.values.items():
            want = ref[name]
            got = np.atleast_1d(value).tolist()
            want = want if isinstance(want, list) else [want]
            if len(got) == 1 and len(want) > 1:
                got = got * len(want)
            if len(want) == 1 and len(got) > 1:
                want = want * len(got)          # a single number the engine spread over every student
            assert len(got) == len(want), (formula, name)
            for g, w in zip(got, want):
                assert _close(float(g), float(w)), (seed, formula, name, g, w)


# ---------- Excel, recalculated by LibreOffice ----------
def _recalc(paths, tmp_path):
    profile = tmp_path / "profile" / "user"
    profile.mkdir(parents=True)
    (profile / "registrymodifications.xcu").write_text(
        '<?xml version="1.0" encoding="UTF-8"?><oor:items xmlns:oor="http://openoffice.org/2001/registry" '
        'xmlns:xs="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
        '<item oor:path="/org.openoffice.Office.Calc/Formula/Load"><prop oor:name="OOXMLRecalcMode" oor:op="fuse">'
        '<value>0</value></prop></item></oor:items>')
    subprocess.run(["soffice", f"-env:UserInstallation={(tmp_path / 'profile').as_uri()}", "--headless", "--calc",
                    "--convert-to", "xlsx", "--outdir", str(tmp_path / "out"), *map(str, paths)],
                   check=True, capture_output=True, timeout=600)
    return [openpyxl.load_workbook(tmp_path / "out" / p.name, data_only=True) for p in paths]


@pytest.mark.skipif(shutil.which("soffice") is None, reason="LibreOffice not installed")
def test_excel_formulas_match_engine_on_random_formulas(tmp_path):
    rng = random.Random(int(os.environ.get("FUZZ_SEED", 2026)))
    cases, paths = [], []
    orig = xr._cached
    xr._cached = lambda v: 12345.0             # wrong on purpose: LibreOffice must recalculate every formula
    try:
        for i in range(int(os.environ.get("FUZZ_CASES", 30))):
            data, ds = random_class(rng)
            formula = random_formula(rng, ds)
            res = ge.run_formula(formula, ge.formula_inputs(ds), len(ds.students))
            last = [s["name"] for s in res.steps if np.ndim(s["value"])]
            book = xr.build_report(ds, res, formula, 2, last[-1] if last else "", [],
                                   [{"name": "grades.csv", "data": data, "label": "Gradescope"}])
            p = tmp_path / f"case{i}.xlsx"
            p.write_bytes(book)
            cases.append((formula, ds, res))
            paths.append(p)
    finally:
        xr._cached = orig
    books = _recalc(paths, tmp_path)
    checked = 0
    for (formula, ds, res), wb in zip(cases, books):
        values_only = " ".join(str(c) for r in wb["Settings & log"].iter_rows(values_only=True) for c in r if c)
        names = [s["name"] for s in res.steps]
        for step in res.steps:
            label = step["name"] if names.count(step["name"]) == 1 else f"{step['name']} (line {step['line']})"
            if f"{label} (line" in values_only or f"{step['name']} (line {step['line']})" in values_only:
                continue                       # written as plain numbers on purpose, and listed in the log
            if np.ndim(step["value"]) == 0:
                continue                       # single numbers live on Settings & log, checked elsewhere
            ws = wb[label[:31]]
            head = [c.value for c in ws[2]]
            col = len(head) - 1 - head[::-1].index(step["name"])
            for r, want in enumerate(step["value"]):
                got = ws.cell(row=3 + r, column=col + 1).value
                if math.isfinite(want):
                    assert isinstance(got, (int, float)) and math.isclose(got, want, rel_tol=1e-9, abs_tol=1e-9), \
                        (formula, label, r, got, want)
                    checked += 1
    assert checked > 300
