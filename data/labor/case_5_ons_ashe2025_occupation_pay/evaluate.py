"""Score the report against merged source branches and published group medians."""
from __future__ import annotations

from decimal import Decimal, ROUND_HALF_UP
import json
import math
import operator
from pathlib import Path
import re
import sys

from openpyxl import load_workbook
from openpyxl.formula import Tokenizer
from openpyxl.utils.cell import coordinate_to_tuple, column_index_from_string

HERE = Path(__file__).resolve().parent
SHEET = "Occupation alerts"
HEADERS = (
    "Major group", "Sub-major group", "Minor group", "SOC code",
    "Unit occupation", "Unit median (£/hour)", "Benchmark SOC code",
    "Benchmark median (£/hour)",
    "Median gap (£/hour)", "Unit P10 (£/hour)",
)
ARITHMETIC = {"+": operator.add, "-": operator.sub,
              "*": operator.mul, "/": operator.truediv}
PRECEDENCE = {"+": 1, "-": 1, "*": 2, "/": 2}
REFERENCE = re.compile(
    r"(?:(?:'" + re.escape(SHEET) + r"')!)?(\$?[A-Z]{1,3}\$?[1-9][0-9]{0,6})",
    re.IGNORECASE,
)


def source_data(input_path):
    """Resolve group scope from native merge ranges, without filling beyond them."""
    workbook = load_workbook(input_path, data_only=True)
    sheet = workbook["Published earnings"]
    merged = {}
    for area in sheet.merged_cells.ranges:
        col = area.min_col
        if col == area.max_col and col <= 3:
            anchor = sheet.cell(area.min_row, col).value
            for row in range(area.min_row, area.max_row + 1):
                merged[row, col] = anchor
    groups, occupations = {}, []
    for row in range(2, sheet.max_row + 1):
        code, name, median, p10 = (sheet.cell(row, col).value for col in range(4, 8))
        if not isinstance(code, str) or not code.isdecimal():
            continue
        depth = min(3, len(code))
        path = tuple(merged.get((row, col), sheet.cell(row, col).value)
                     for col in range(1, depth + 1))
        if not all(isinstance(label, str) for label in path):
            raise ValueError(f"Source path is incomplete at {code}")
        if len(code) < 4:
            groups[path] = (code, median)
        else:
            occupations.append((*path, code, name, median, p10))
    workbook.close()
    return groups, occupations


def reference(input_path):
    groups, occupations = source_data(input_path)
    selected = []
    for major, submajor, minor, code, name, median, p10 in occupations:
        path = (major, submajor, minor)
        hierarchy = [groups[path[:depth]] for depth in (3, 2, 1)]
        if type(median) not in (int, float) or any(
                type(amount) not in (int, float) for _, amount in hierarchy):
            continue
        benchmark_code, benchmark = min(hierarchy, key=lambda group: group[1])
        gap = Decimal(str(median)) - Decimal(str(benchmark))
        if gap <= Decimal("-0.50"):
            selected.append((*path, code, name, median, benchmark_code, benchmark, gap, p10))
    return selected


def candidate_value(sheet, cell, body, seen=frozenset()):
    if cell.data_type != "f":
        return cell.value
    if cell.coordinate in seen or len(seen) >= 20 or len(cell.value) > 300:
        raise ValueError(f"Invalid formula at {cell.coordinate}")
    visited = seen | {cell.coordinate}
    tokens = iter(token for token in Tokenizer(cell.value).items if token.type != "WHITE-SPACE")
    current = next(tokens, None)

    def consume(kind, subtype=None, literal=None):
        nonlocal current
        if (current is None or current.type != kind
                or (subtype is not None and current.subtype != subtype)
                or (literal is not None and current.value.upper() != literal)):
            return None
        token, current = current, next(tokens, None)
        return token

    def require(kind, subtype):
        if not consume(kind, subtype):
            raise ValueError(f"Invalid Excel formula at {cell.coordinate}")

    def atom():
        token = consume("OPERATOR-PREFIX")
        if token and token.value in ("+", "-"):
            value = atom()
            return value if token.value == "+" else -value
        if consume("PAREN", "OPEN"):
            value = expression()
            require("PAREN", "CLOSE")
            return value
        if consume("FUNC", "OPEN", "ROUND("):
            number = expression()
            require("SEP", "ARG")
            places = expression()
            require("FUNC", "CLOSE")
            if not places.is_finite() or not -15 <= places <= 15:
                raise ValueError(f"Unsupported ROUND precision at {cell.coordinate}")
            quantum = Decimal(1).scaleb(-int(places))
            return number.quantize(quantum, rounding=ROUND_HALF_UP)
        token = consume("OPERAND")
        if token and token.subtype == "NUMBER":
            return Decimal(token.value)
        if token and token.subtype == "RANGE":
            ref = REFERENCE.fullmatch(token.value)
            if ref:
                row, col = coordinate_to_tuple(ref[1].replace("$", "").upper())
                top, left, bottom, right = body
                if top <= row <= bottom and left + 5 <= col <= right:
                    value = candidate_value(sheet, sheet.cell(row, col), body, visited)
                    if type(value) in (int, float, Decimal):
                        return Decimal(str(value))
        raise ValueError(f"Unsupported same-sheet numeric formula at {cell.coordinate}")

    def expression(minimum=1):
        value = atom()
        while current is not None and current.type == "OPERATOR-INFIX":
            precedence = PRECEDENCE.get(current.value, 0)
            if precedence < minimum:
                break
            operation = consume("OPERATOR-INFIX").value
            value = ARITHMETIC[operation](value, expression(precedence + 1))
        return value

    value = expression()
    if current is not None:
        raise ValueError(f"Unexpected Excel token in formula at {cell.coordinate}")
    return value


def report_layout(rows):
    display = [list(row) for row in rows]
    merges = set()
    for col in range(3):
        first = 0
        while first < len(rows):
            last = first + 1
            key = rows[first][:col + 1]
            while last < len(rows) and rows[last][:col + 1] == key:
                display[last][col] = None
                last += 1
            if last > first + 1:
                merges.add((first + 1, col, last, col))
            first = last
    return display, merges


def check_visibility(sheet, top, left, bottom, right):
    for row in range(top, bottom + 1):
        dim = sheet.row_dimensions.get(row)
        if (dim is None and sheet.sheet_format.zeroHeight) or (
                dim is not None and (dim.hidden or dim.height == 0)):
            raise ValueError(f"Hidden report row {row}")
    for dim in sheet.column_dimensions.values():
        first = dim.min or column_index_from_string(dim.index)
        if first <= right and (dim.max or first) >= left and (dim.hidden or dim.width == 0):
            raise ValueError(f"Hidden report column {dim.index}")


def evaluate(submission_path):
    errors = []
    try:
        rows, expected_merges = report_layout(reference(HERE / "input.xlsx"))
        book = load_workbook(submission_path, keep_links=False)
        if book.sheetnames != [SHEET] or book[SHEET].sheet_state != "visible":
            raise ValueError(f"Expected just one visible worksheet, {SHEET}")
        sheet = book[SHEET]
        filled = [cell for cell in sheet._cells.values() if cell.value is not None]
        origins = [(cell.row, cell.column) for cell in filled if cell.value == HEADERS[0]
                   and tuple(sheet.cell(cell.row, cell.column + col).value
                             for col in range(len(HEADERS))) == HEADERS]
        if len(origins) != 1:
            raise ValueError("Expected one report with the specified headers")
        top, left = origins[0]
        bottom, right = top + len(rows), left + len(HEADERS) - 1
        check_visibility(sheet, top, left, bottom, right)
        if any(not (top <= cell.row <= bottom and left <= cell.column <= right) for cell in filled):
            errors.append("Extra content outside the report")
        actual_merges = {
            (area.min_row - top, area.min_col - left, area.max_row - top, area.max_col - left)
            for area in sheet.merged_cells.ranges
            if area.max_row >= top and area.min_row <= bottom
            and area.max_col >= left and area.min_col <= right
        }
        if actual_merges != expected_merges:
            errors.append("Incorrect occupational group merge ranges")
        body = (top + 1, left, bottom, right)
        for offset, row in enumerate(rows, 1):
            for col, expected in enumerate(row):
                cell = sheet.cell(top + offset, left + col)
                actual = candidate_value(sheet, cell, body)
                if type(expected) in (int, float, Decimal):
                    ok = type(actual) in (int, float, Decimal) and math.isclose(
                        actual, float(expected), rel_tol=0, abs_tol=1e-9)
                else:
                    ok = type(actual) is type(expected) and actual == expected
                if not ok:
                    errors.append(f"{cell.coordinate}: expected {expected!r}, received {actual!r}")
        book.close()
    except Exception as exc:
        errors.append(f"{type(exc).__name__}: {exc}")
    return {"passed": not errors, "hard_task_success": int(not errors),
            "errors": errors[:30], "error_count": len(errors)}


if __name__ == "__main__":
    candidate = Path(sys.argv[1]) if len(sys.argv) > 1 else HERE / "gold_output.xlsx"
    print(json.dumps(evaluate(candidate), ensure_ascii=False, indent=2))
