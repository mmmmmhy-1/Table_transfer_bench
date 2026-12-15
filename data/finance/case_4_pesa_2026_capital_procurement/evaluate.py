"""Score a submitted report against a fresh reconstruction of the supplied input."""
import argparse
from functools import lru_cache
from importlib.util import module_from_spec, spec_from_file_location
import json
import math
import operator
from pathlib import Path
import re

from openpyxl import load_workbook
from openpyxl.formula import Tokenizer
from openpyxl.utils.cell import coordinate_to_tuple, get_column_letter, range_boundaries

CASE_DIR = Path(__file__).resolve().parent
ARITHMETIC = {
    "+": (1, operator.add), "-": (1, operator.sub),
    "*": (2, operator.mul), "/": (2, operator.truediv),
    "^": (3, math.pow),
}


def require(condition, message):
    if not condition:
        raise ValueError(message)


def load_reference():
    # The benchmark imports evaluators by file path without adding the case to sys.path.
    spec = spec_from_file_location("_case_source_reference", CASE_DIR / "verify_reference.py")
    module = module_from_spec(spec)
    spec.loader.exec_module(module)
    return module.reference(CASE_DIR / "input.xlsx")


def is_number(value):
    return type(value) in (float, int) and math.isfinite(value)


def normalize_label(value):
    return " ".join(value.split()).replace("’", "'") if isinstance(value, str) else value


def offset_bounds(area, row, col):
    left, top, right, bottom = range_boundaries(area)
    return col + left - 1, row + top - 1, col + right - 1, row + bottom - 1


class Arithmetic:
    """Read a small Excel arithmetic language using live same-sheet cell contents."""
    def __init__(self, formula, name, scalar, numeric_cells):
        self.tokens = [token for token in Tokenizer(formula).items if token.type != "WHITE-SPACE"]
        self.index = 0
        self.name = name
        self.scalar = scalar
        self.numeric_cells = numeric_cells

    def peek(self):
        return self.tokens[self.index] if self.index < len(self.tokens) else None

    def pop(self):
        item = self.peek()
        require(item is not None, "Incomplete formula")
        self.index += 1
        return item

    def close(self, kind):
        token = self.pop()
        require((token.type, token.subtype) == (kind, "CLOSE"), "Unmatched formula parentheses")

    def location(self, text):
        if "!" in text:
            sheet, text = text.rsplit("!", 1)
            if sheet.startswith("'") and sheet.endswith("'"):
                sheet = sheet[1:-1].replace("''", "'")
            require(sheet.casefold() == self.name.casefold(), "Expected a reference to this worksheet")
        require(re.fullmatch(r"\$?[A-Z]{1,3}\$?[1-9][0-9]{0,6}", text, re.I), "Invalid A1 reference")
        row, col = coordinate_to_tuple(text.replace("$", "").upper())
        require(row <= 1048576 and col <= 16384, "Reference outside the worksheet")
        return row, col

    def atom(self):
        token = self.pop()
        shape = (token.type, token.subtype)
        if token.type == "OPERATOR-PREFIX" and token.value in ("+", "-"):
            val = self.atom()
            return val if token.value == "+" else -val
        if shape == ("PAREN", "OPEN"):
            val = self.expression(1)
            self.close("PAREN")
            return val
        if shape == ("OPERAND", "NUMBER"):
            val = float(token.value)
            require(is_number(val), "Non-finite formula number")
            return val
        if shape == ("OPERAND", "RANGE"):
            return self.scalar(*self.location(token.value))
        if shape == ("FUNC", "OPEN") and token.value.upper() == "SUM(":
            arg = self.pop()
            require((arg.type, arg.subtype) == ("OPERAND", "RANGE"), "SUM needs one rectangular range")
            ends = arg.value.split(":")
            require(len(ends) == 2, "SUM needs one rectangular range")
            r1, c1 = self.location(ends[0])
            r2, c2 = self.location(ends[1])
            self.close("FUNC")
            # Excel SUM ignores text and true blanks anywhere in the rectangle.
            return math.fsum(self.scalar(r, c) for r, c in self.numeric_cells
                             if min(r1, r2) <= r <= max(r1, r2) and min(c1, c2) <= c <= max(c1, c2))
        raise ValueError("Use numeric literals, local references, arithmetic or SUM over one rectangle")

    def expression(self, minimum):
        result = self.atom()
        while self.peek() is not None and self.peek().type == "OPERATOR-POSTFIX":
            require(self.pop().value == "%", "Unsupported postfix operator")
            result /= 100
        while self.peek() is not None and self.peek().type == "OPERATOR-INFIX":
            symbol = self.peek().value
            require(symbol in ARITHMETIC, "Unsupported arithmetic operator")
            precedence, operation = ARITHMETIC[symbol]
            if precedence < minimum:
                break
            self.pop()
            result = operation(result, self.expression(precedence + 1))
            require(is_number(result), "Non-finite formula result")
        return result

    def calculate(self):
        value = self.expression(1)
        require(self.peek() is None, "Unexpected formula tokens")
        return value


def check_workbook(path, report):
    """Check labels, header paths, body merges, signed quantities, and genuine blanks."""
    book = load_workbook(path, data_only=False)
    try:
        title = report["sheet"]
        require(book.sheetnames == [title] and book[title].sheet_state == "visible",
                f"Expected one visible worksheet named {title!r}")
        sheet = book[title]
        require(not sheet.sheet_format.zeroHeight and not any(v.hidden for v in sheet.row_dimensions.values())
                and not any(v.hidden for v in sheet.column_dimensions.values()), "Hidden rows or columns")
        nonempty = {(c.row, c.column): c for c in sheet._cells.values()
                    if c.value is not None or c.data_type in ("s", "str", "inlineStr")}
        anchor = normalize_label(report["anchor"])
        hits = [k for k, c in nonempty.items() if normalize_label(c.value) == anchor]
        require(len(hits) == 1, f"Expected one {anchor!r} table anchor")
        row0, col0 = hits[0]
        expected = {}
        merges = set()
        for area, label in report["headers"]:
            left, top, right, bottom = offset_bounds(area, row0, col0)
            expected[top, left] = label
            if top != bottom or left != right:
                merges.add((left, top, right, bottom))
        for area in report.get("body_merges", []):
            merges.add(offset_bounds(area, row0, col0))
        require(merges == {r.bounds for r in sheet.merged_cells.ranges},
                "The semantic header or row-group merges differ")
        for row, record in enumerate(report["rows"], row0 + report["header_rows"]):
            for col, value in enumerate(record, col0):
                if value is not None:
                    expected[row, col] = value
        for coord in nonempty.keys() - expected.keys():
            raise ValueError(f"Unexpected value at {nonempty[coord].coordinate}")

        numeric_cells = {pos for pos, value in expected.items() if is_number(value)}
        active = set()

        @lru_cache(maxsize=None)
        def scalar(row, col):
            pos = row, col
            if pos not in nonempty:
                return 0.0
            cell = nonempty[pos]
            if cell.data_type == "f":
                require(pos not in active, f"Circular reference at {cell.coordinate}")
                active.add(pos)
                try:
                    return Arithmetic(cell.value, title, scalar, numeric_cells).calculate()
                finally:
                    active.remove(pos)
            require(cell.data_type == "n" and is_number(cell.value), f"Expected a number at {cell.coordinate}")
            return cell.value

        for (row, col), value in expected.items():
            address = f"{get_column_letter(col)}{row}"
            cell = nonempty.get((row, col))
            require(cell is not None, f"Missing value at {address}")
            if is_number(value):
                require(math.isclose(scalar(row, col), value, abs_tol=report.get("abs_tol", 1e-8),
                                     rel_tol=report.get("rel_tol", 1e-10)), f"Wrong number at {address}")
            else:
                require(cell.data_type in ("s", "inlineStr", "str") and
                        normalize_label(cell.value) == normalize_label(value), f"Wrong label at {address}")
    finally:
        book.close()


def evaluate(path):
    try:
        check_workbook(path, load_reference())
        return {"hard_task_success": 1, "passed": True, "error_count": 0, "errors": [], "score": 1, "message": "Report passed."}
    except Exception as exc:
        message = str(exc) or type(exc).__name__
        return {"hard_task_success": 0, "passed": False, "error_count": 1, "errors": [message], "score": 0, "message": message}


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("submission", type=Path)
    outcome = evaluate(parser.parse_args().submission)
    print(json.dumps(outcome, ensure_ascii=False))
    raise SystemExit(0 if outcome["hard_task_success"] else 1)
