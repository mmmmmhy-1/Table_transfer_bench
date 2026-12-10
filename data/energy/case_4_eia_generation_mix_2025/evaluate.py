"""Score a Renewable mix submission. Usable by the benchmark runner or the CLI."""
from __future__ import annotations

import argparse
import ast
import importlib.util
import json
import math
import operator
import re
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils.cell import get_column_letter

ROOT = Path(__file__).resolve().parent
spec = importlib.util.spec_from_file_location("eia_generation_reference", ROOT / "verify_reference.py")
reference = importlib.util.module_from_spec(spec)
spec.loader.exec_module(reference)

OPS = {ast.Add: operator.add, ast.Sub: operator.sub, ast.Mult: operator.mul, ast.Div: operator.truediv}
CELL = re.compile(r"[A-Z]{1,3}[1-9][0-9]{0,6}\Z")
TOL = 1e-7


def numeric(value):
    return type(value) in (int, float) and math.isfinite(value)


def arithmetic_reader(sheet, allowed):
    memo = {}
    active = set()

    def read(address):
        if address not in allowed:
            raise ValueError(f"Formula refers outside the numeric report body: {address}")
        if address in memo:
            return memo[address]
        if address in active:
            raise ValueError(f"Circular reference at {address}")
        cell = sheet[address]
        if cell.data_type != "f":
            if not numeric(cell.value) or cell.data_type != "n":
                raise ValueError(f"Expected a numeric Excel value at {address}")
            return cell.value
        active.add(address)
        try:
            formula = cell.value[1:].strip().upper().replace("'RENEWABLE MIX'!", "").replace("$", "")
            if len(formula) > 2000 or not re.fullmatch(r"[ A-Z0-9.+*/()\-]+", formula):
                raise ValueError(f"Unsupported arithmetic at {address}")
            def compute(node):
                if isinstance(node, ast.Constant) and numeric(node.value):
                    return node.value
                if isinstance(node, ast.Name) and CELL.fullmatch(node.id):
                    return read(node.id)
                if isinstance(node, ast.UnaryOp) and isinstance(node.op, (ast.UAdd, ast.USub)):
                    value = compute(node.operand)
                    return -value if isinstance(node.op, ast.USub) else value
                if isinstance(node, ast.BinOp) and type(node.op) in OPS:
                    return OPS[type(node.op)](compute(node.left), compute(node.right))
                raise ValueError(f"Unsupported arithmetic at {address}")
            value = compute(ast.parse(formula, mode="eval").body)
            if not numeric(value):
                raise ValueError(f"Non-numeric formula result at {address}")
            memo[address] = value
            return value
        finally:
            active.remove(address)
    return read


def errors_for(submission):
    rows = reference.reference_rows()
    book = load_workbook(submission, keep_links=False)
    cached = None
    try:
        if book.sheetnames != ["Renewable mix"] or book.active.sheet_state != "visible":
            return ["Expected one visible worksheet named Renewable mix"]
        s = book.active
        cells = [c for c in s._cells.values() if c.value is not None or c.data_type in ("s", "inlineStr", "str")]
        anchors = [c for c in cells if c.value == "Reporting sector"]
        if len(anchors) != 1:
            return ["Expected one Reporting sector header"]
        top, left = anchors[0].row, anchors[0].column
        last_row = top + 1 + len(rows)
        last_col = left + 7
        if any(not(top <= c.row <= last_row and left <= c.column <= last_col) for c in cells):
            return ["Unexpected populated cells outside the report"]
        if any(d.hidden and top <= r <= last_row for r, d in s.row_dimensions.items()) or any(
                d.hidden and (d.min or 1) <= last_col and (d.max or 1) >= left for d in s.column_dimensions.values()):
            return ["All report rows and columns must be visible"]
        expected_merges = {(0, 0, 1, 0), (0, 1, 1, 1), (0, 2, 0, 3), (0, 4, 0, 5), (0, 6, 0, 7)}
        n = len(reference.TYPES)
        expected_merges.update((2+i, 0, 2+i+n-1, 0) for i in range(0, len(rows), n))
        actual = {(r.min_row-top, r.min_col-left, r.max_row-top, r.max_col-left) for r in s.merged_cells.ranges}
        if expected_merges != actual:
            return ["The sector blocks or the two header levels have incorrect merges"]
        headers = [(0,0,"Reporting sector"),(0,1,"Generation source"),(0,2,"2024"),(0,4,"2025"),(0,6,"Change, 2025 vs 2024")]
        headers.extend((1, j, v) for j, v in enumerate(["GWh","Share of sector","GWh","Share of sector","GWh","Mix shift (pp)"],2))
        for i, j, v in headers:
            if str(s.cell(top+i, left+j).value) != v:
                return [f"Wrong column header at {s.cell(top+i, left+j).coordinate}"]
        allowed = {f"{get_column_letter(j)}{i}" for i in range(top+2,last_row+1) for j in range(left+2,last_col+1)}
        value_at = arithmetic_reader(s, allowed)
        problems = []
        for i, row in enumerate(rows):
            r = top + 2 + i
            if (i % n == 0 and s.cell(r,left).value != row[0]) or s.cell(r,left+1).value != row[1]:
                return [f"Wrong sector or generation source at row {r}"]
            for j, want in enumerate(row[2:],2):
                cell = s.cell(r,left+j)
                value = value_at(cell.coordinate)
                reason = None
                if not math.isclose(value,want,rel_tol=0,abs_tol=TOL):
                    reason = "Wrong numerical value"
                elif cell.data_type == "f":
                    if cached is None:
                        cached = load_workbook(submission, data_only=True, keep_links=False)
                    saved = cached.active[cell.coordinate].value
                    if saved is not None and not (numeric(saved) and math.isclose(saved,want,rel_tol=0,abs_tol=TOL)):
                        reason = "Stale formula cache"
                if reason:
                    problems.append(f"{reason} at {cell.coordinate}")
                    if len(problems) >= 12:
                        return problems
        return problems
    finally:
        book.close()
        if cached is not None:
            cached.close()


def evaluate(submission):
    try:
        errors = errors_for(Path(submission))
    except Exception as exc:
        errors = [f"{type(exc).__name__}: {exc}"]
    return {"hard_task_success": int(not errors), "errors": errors}


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("submission", nargs="?", type=Path, default=ROOT / "gold_output.xlsx")
    outcome = evaluate(parser.parse_args().submission)
    print(json.dumps(outcome, indent=2))
    raise SystemExit(int(outcome["hard_task_success"] != 1))
