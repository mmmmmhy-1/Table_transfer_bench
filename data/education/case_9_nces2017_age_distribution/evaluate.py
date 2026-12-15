"""Self-contained, bounded evaluator for numeric Excel report formulas.

No Python eval; unsupported Excel syntax fails closed. Copy this source into a
case evaluator rather than adding a shared runtime dependency to a case package.
"""
import math
import re
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP, localcontext
from openpyxl.formula import Tokenizer
from openpyxl.utils.cell import range_boundaries


class FormulaError(ValueError):
    pass


_EXCEL_NUMBER = re.compile(r'(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)(?:[Ee][+-]?[0-9]+)?\Z')
_EXCEL_REFERENCE = re.compile(r'\$?[A-Za-z]{1,3}\$?[1-9][0-9]{0,6}(?::\$?[A-Za-z]{1,3}\$?[1-9][0-9]{0,6})?\Z')


def numeric_value(ws, cell, bounds, cached_ws=None, seen=frozenset(), _state=None):
    """Return a literal or independently calculate a numeric formula.

    bounds=(min_col,min_row,max_col,max_row) is the permitted report rectangle.
    Literal type validation is the case caller's responsibility. Formula cached
    results, when present, must agree with the expression, including type.
    """
    if isinstance(cell, str):
        cell = ws[cell]
    if cell.data_type != 'f':
        if cell.data_type == 'e':
            raise FormulaError('Referenced Excel error at ' + cell.coordinate)
        return cell.value
    key = cell.coordinate
    if key in seen:
        raise FormulaError('Circular or excessively deep formula at ' + key)
    if _state is None:
        _state = {'memo': {}, 'reference_cells': 0, 'formula_cells': 0}
    if key in _state['memo']:
        return _state['memo'][key]
    if len(seen) >= 40:
        raise FormulaError('Circular or excessively deep formula at ' + key)
    _state['formula_cells'] += 1
    if _state['formula_cells'] > 6000:
        raise FormulaError('Formula dependency budget exceeded')
    formula = cell.value
    if not isinstance(formula, str) or not formula.startswith('=') or len(formula) > 1200:
        raise FormulaError('Invalid or oversized formula')
    visited = seen | {key}
    try:
        tokens = [t for t in Tokenizer(formula).items if t.type != 'WHITE-SPACE']
    except Exception as exc:
        raise FormulaError('Invalid Excel formula syntax') from exc
    if not tokens or len(tokens) > 300:
        raise FormulaError('Empty or oversized formula')

    def number(value):
        if value is None:
            return Decimal(0)
        if isinstance(value, bool) or not isinstance(value, (int, float, Decimal)):
            raise FormulaError('Non-numeric formula operand')
        result = Decimal(str(value))
        if not result.is_finite():
            raise FormulaError('Non-finite formula operand')
        return result

    def reference(text):
        if any(x in text for x in ('[', ']', '#')):
            raise FormulaError('External or structured references are not permitted')
        ref = text
        if '!' in text:
            owner, ref = text.rsplit('!', 1)
            if owner.startswith("'"):
                if not owner.endswith("'") or len(owner) < 2:
                    raise FormulaError('Malformed quoted worksheet name')
                interior = owner[1:-1]
                if "'" in interior.replace("''", ''):
                    raise FormulaError('Unescaped worksheet quote')
                owner = interior.replace("''", "'")
            elif not re.fullmatch(r'[^\W\d][\w.]*', owner, re.UNICODE):
                raise FormulaError('Malformed unquoted worksheet name')
            if owner.casefold() != ws.title.casefold():
                raise FormulaError('Only same-worksheet references are supported')
        if not _EXCEL_REFERENCE.fullmatch(ref):
            raise FormulaError('Invalid A1 reference')
        a, b, c, d = range_boundaries(ref.replace('$', '').upper())
        if c is None or d is None:
            c, d = a, b
        x1, y1, x2, y2 = bounds
        if a < x1 or b < y1 or c > x2 or d > y2 or c < a or d < b:
            raise FormulaError('Reference leaves the permitted report')
        size = (c-a+1)*(d-b+1)
        if size > 6000:
            raise FormulaError('Oversized formula reference')
        _state['reference_cells'] += size
        if _state['reference_cells'] > 60000:
            raise FormulaError('Formula reference budget exceeded')
        values = [numeric_value(ws, ws.cell(r, col), bounds, cached_ws, visited, _state)
                  for r in range(b, d+1) for col in range(a, c+1)]
        # Report operands may be numeric, text labels/flags, or blank.  Boolean
        # and date/time cells are not numeric report measurements; do not let an
        # aggregate silently drop them and make a malformed report look valid.
        if any(isinstance(v, bool) or not isinstance(v, (int, float, Decimal, str, type(None)))
               for v in values):
            raise FormulaError('Boolean or date/time formula reference')
        return values if ':' in ref else values[0]

    def flatten(items):
        for item in items:
            if isinstance(item, list):
                yield from flatten(item)
            else:
                yield item

    def function(name, arguments):
        name = name.upper()
        if name not in ('SUM', 'MIN', 'MAX', 'ABS', 'ROUND', 'COUNT', 'AVERAGE'):
            raise FormulaError('Unsupported function: ' + name)
        if name in ('SUM', 'MIN', 'MAX', 'COUNT', 'AVERAGE'):
            if not arguments:
                raise FormulaError('Missing function arguments')
            # Excel aggregate functions ignore text/blank values in references.
            nums = [number(v) for v in flatten(arguments)
                    if isinstance(v, (int, float, Decimal)) and not isinstance(v, bool)]
            if name == 'COUNT':
                return Decimal(len(nums))
            if name == 'SUM':
                return sum(nums, Decimal(0))
            if name == 'MIN':
                return min(nums) if nums else Decimal(0)
            if name == 'MAX':
                return max(nums) if nums else Decimal(0)
            if not nums:
                raise FormulaError('AVERAGE has no numeric values')
            return sum(nums, Decimal(0))/len(nums)
        if any(isinstance(v, list) for v in arguments):
            raise FormulaError('Scalar function received a range')
        if name == 'ABS' and len(arguments) == 1:
            return abs(number(arguments[0]))
        if name == 'ROUND' and len(arguments) == 2:
            places = number(arguments[1])
            if places != places.to_integral_value() or abs(places) > 15:
                raise FormulaError('Invalid rounding precision')
            return number(arguments[0]).quantize(Decimal(1).scaleb(-int(places)), rounding=ROUND_HALF_UP)
        raise FormulaError('Invalid function argument count')

    class Parser:
        def __init__(self):
            self.index = 0
            self.depth = 0

        def peek(self):
            return tokens[self.index] if self.index < len(tokens) else None

        def pop(self):
            token = self.peek()
            if token is None:
                raise FormulaError('Unexpected end of formula')
            self.index += 1
            return token

        def expr(self, minimum=0):
            self.depth += 1
            if self.depth > 60:
                raise FormulaError('Excessive expression nesting')
            try:
                token = self.pop()
                if token.type == 'OPERATOR-PREFIX' and token.value in ('+', '-'):
                    left = number(self.expr(3))
                    if token.value == '-':
                        left = -left
                elif token.type == 'PAREN' and token.subtype == 'OPEN':
                    left = self.expr()
                    close = self.pop()
                    if close.type != 'PAREN' or close.subtype != 'CLOSE':
                        raise FormulaError('Unbalanced parentheses')
                elif token.type == 'FUNC' and token.subtype == 'OPEN':
                    args = []
                    current = self.peek()
                    if current is not None and current.type == 'FUNC' and current.subtype == 'CLOSE':
                        self.pop()
                    else:
                        while True:
                            args.append(self.expr())
                            delim = self.pop()
                            if delim.type == 'FUNC' and delim.subtype == 'CLOSE':
                                break
                            if delim.type != 'SEP' or delim.subtype != 'ARG':
                                raise FormulaError('Invalid function separator')
                            next_token = self.peek()
                            if next_token is None or (next_token.type == 'FUNC' and next_token.subtype == 'CLOSE'):
                                raise FormulaError('Empty trailing function argument')
                    left = function(token.value[:-1], args)
                elif token.type == 'OPERAND' and token.subtype == 'NUMBER':
                    if not _EXCEL_NUMBER.fullmatch(token.value):
                        raise FormulaError('Invalid Excel numeric literal')
                    left = number(Decimal(token.value))
                elif token.type == 'OPERAND' and token.subtype == 'RANGE':
                    left = reference(token.value)
                else:
                    raise FormulaError('Unsupported expression token')
                precedence = {'+': 1, '-': 1, '*': 2, '/': 2}
                while self.peek() is not None:
                    current = self.peek()
                    if current.type == 'OPERATOR-POSTFIX' and current.value == '%':
                        self.pop()
                        left = number(left)/100
                        continue
                    if current.type != 'OPERATOR-INFIX' or current.value not in precedence:
                        break
                    level = precedence[current.value]
                    if level < minimum:
                        break
                    self.pop()
                    right = number(self.expr(level+1))
                    left = number(left)
                    if current.value == '+':
                        left += right
                    elif current.value == '-':
                        left -= right
                    elif current.value == '*':
                        left *= right
                    else:
                        left /= right
                return left
            finally:
                self.depth -= 1

    try:
        with localcontext() as ctx:
            ctx.prec = 40
            parser = Parser()
            calculated = number(parser.expr())
            if parser.peek() is not None:
                raise FormulaError('Unexpected trailing formula token')
    except (ArithmeticError, InvalidOperation, RecursionError) as exc:
        raise FormulaError('Invalid numeric formula calculation') from exc
    if cached_ws is not None:
        cached = cached_ws[key].value
        if cached is not None:
            numeric_cached = number(cached)
            if not math.isclose(float(numeric_cached), float(calculated), rel_tol=1e-10, abs_tol=1e-10):
                raise FormulaError('Formula and cached value disagree at ' + key)
    value = float(calculated)
    if not math.isfinite(value):
        raise FormulaError('Non-finite result')
    _state['memo'][key] = value
    return value


# This file is concatenated after the self-contained numeric formula helper.
import argparse
import hashlib
import json
import sys
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils.cell import get_column_letter

BASE = Path(__file__).resolve().parent
TITLE = "Enrollment age distribution, fall 2017"
STUB = "Attendance status and age of student"
NOTES = [
    "Percent of students with known age; students whose age is unknown are excluded.",
    "# Rounds to zero.",
    "Detail may not sum to totals because of rounding.",
]
LEAF_PATHS = [
    ("Undergraduate", "Public", "4-year"),
    ("Undergraduate", "Public", "2-year"),
    ("Undergraduate", "Private nonprofit", "4-year"),
    ("Undergraduate", "Private nonprofit", "2-year"),
    ("Undergraduate", "Private for-profit", "4-year"),
    ("Undergraduate", "Private for-profit", "2-year"),
    ("Postbaccalaureate", "Public"),
    ("Postbaccalaureate", "Private nonprofit"),
    ("Postbaccalaureate", "Private for-profit"),
]


def normalize(value):
    return " ".join(value.split()).casefold() if isinstance(value, str) else value


def occupied(ws):
    # Do not traverse a million rows merely because an empty far cell is styled.
    return [c for c in ws._cells.values() if c.value is not None]


def unique_cell(ws, label):
    found = [c for c in occupied(ws) if c.data_type != "f" and normalize(c.value) == normalize(label)]
    if len(found) != 1:
        raise ValueError(f"Expected one {label!r} anchor, found {len(found)}")
    return found[0]


def pinned_input():
    metadata = json.loads((BASE / "metadata.json").read_text(encoding="utf-8"))
    pinned = metadata.get("integration", {}).get("package_workbook_sha256", {}).get("input.xlsx")
    if not pinned:
        raise ValueError("Case input SHA-256 has not been pinned")
    path = BASE / "input.xlsx"
    if hashlib.sha256(path.read_bytes()).hexdigest() != pinned:
        raise ValueError("Case input SHA-256 mismatch")
    return path


def expected():
    """Recompute expected shares from trusted Input, never from Gold."""
    wb = load_workbook(pinned_input(), data_only=False)
    if wb.sheetnames != ["Enrollment extract"]:
        raise ValueError("Unexpected case input worksheet")
    ws = wb.active
    panels = {}
    age_order = None
    for status in ("Full-time", "Part-time"):
        anchor = unique_cell(ws, status)
        r, c = anchor.row, anchor.column
        if ws.cell(r + 1, c).value != "Age":
            raise ValueError("Input age header missing")
        for j, path in enumerate(LEAF_PATHS, 1):
            if normalize(ws.cell(r + 1, c + j).value) != normalize(" ".join(path)):
                raise ValueError("Input leaf sector header mismatch")
        panel = {}
        for dr in range(2, 13):
            age = ws.cell(r + dr, c).value
            if not isinstance(age, str) or not age.strip() or age in panel:
                raise ValueError("Input age key is blank or duplicated")
            row = []
            for j in range(1, 10):
                cell = ws.cell(r + dr, c + j)
                value = cell.value
                if cell.data_type == "f" or isinstance(value, bool) or not isinstance(value, int) or value < 0:
                    raise ValueError("Input headcount must be a nonnegative integer")
                row.append(value)
            panel[age] = row
        if "Age unknown" not in panel:
            raise ValueError("Input unknown-age category missing")
        order = list(panel)
        if age_order is None:
            age_order = order
        elif order != age_order:
            raise ValueError("Attendance panels have inconsistent age categories")
        panels[status] = panel
    wb.close()
    known = [a for a in age_order if a != "Age unknown"]

    def full_columns(leaf):
        return [sum(leaf[:6]), sum(leaf[:2]), leaf[0], leaf[1],
                sum(leaf[2:4]), leaf[2], leaf[3], sum(leaf[4:6]), leaf[4], leaf[5],
                sum(leaf[6:]), leaf[6], leaf[7], leaf[8]]

    answer = []
    for status in ("All students", "Full-time", "Part-time"):
        counts = {}
        for age in known:
            leaf = ([x + y for x, y in zip(panels["Full-time"][age], panels["Part-time"][age])]
                    if status == "All students" else panels[status][age])
            counts[age] = full_columns(leaf)
        denominators = [sum(counts[age][c] for age in known) for c in range(14)]
        if any(n <= 0 for n in denominators):
            raise ValueError("Known-age denominator must be positive")
        answer.append((status, [100.0] * 14))
        for age in known:
            percentages = []
            for numerator, denominator in zip(counts[age], denominators):
                exact = Decimal(numerator) * 100 / Decimal(denominator)
                rounded = exact.quantize(Decimal("0.1"), rounding=ROUND_HALF_UP)
                percentages.append("#" if exact > 0 and rounded == 0 else float(rounded))
            answer.append((age, percentages))
    return answer


def percentage_point_format(fmt, value):
    """Accept equivalent one-place numeric formats, independently of colors."""
    if not isinstance(fmt, str) or "%" in fmt:
        return False
    sections, buffer, quoted, escaped = [], [], False, False
    for char in fmt:
        if char == ";" and not quoted and not escaped:
            sections.append("".join(buffer))
            buffer = []
        else:
            buffer.append(char)
        if char == '"' and not escaped:
            quoted = not quoted
        escaped = char == "\\" and not escaped
    sections.append("".join(buffer))
    if quoted or len(sections) > 4:
        return False
    condition = re.compile(r"\[(<=|>=|<>|=|<|>)(-?(?:\d+(?:\.\d*)?|\.\d+))\]")
    tests = {"<": lambda x, y: x < y, "<=": lambda x, y: x <= y,
             ">": lambda x, y: x > y, ">=": lambda x, y: x >= y,
             "=": lambda x, y: x == y, "<>": lambda x, y: x != y}
    part = None
    if any(condition.search(section) for section in sections[:2]):
        for section in sections[:3]:
            matched = condition.search(section)
            if matched is None or tests[matched.group(1)](float(value), float(matched.group(2))):
                part = section
                break
    else:
        index = 1 if value < 0 and len(sections) >= 2 else 2 if value == 0 and len(sections) >= 3 else 0
        part = sections[index]
    if part is None:
        return False
    part = re.sub(r'"[^\"]*"', "", part)
    part = re.sub(r"\[[^\]]*\]", "", part)
    part = re.sub(r"[_*\\].", "", part)
    match = re.search(r"([0#?,]+)\.([0#?]+)", part)
    if match is None or match.group(2) != "0":
        return False
    # A trailing comma scales the number by 1,000; it is not a harmless style.
    integer = match.group(1)
    if not re.fullmatch(r"(?:[0#?]+|[0#?]{1,3}(?:,[0#?]{3})+)", integer):
        return False
    rest = part[:match.start()] + part[match.end():]
    return not re.search(r"[0#?,%/A-Za-z]", rest)


def evaluate(path):
    errors = []
    wb = cached = None
    try:
        wanted = expected()
        wb = load_workbook(path, data_only=False)
        cached = load_workbook(path, data_only=True)
        if len(wb.worksheets) != 1 or wb.sheetnames != ["Age distribution"]:
            raise ValueError("Exactly one worksheet named 'Age distribution' is required")
        ws, cws = wb.active, cached.active
        if ws.sheet_state != "visible":
            raise ValueError("The report worksheet must be visible")
        anchor = unique_cell(ws, STUB)
        r, c = anchor.row, anchor.column
        end_r, end_c = r + 2 + len(wanted), c + 14
        title = unique_cell(ws, TITLE)
        if title.row >= r:
            raise ValueError("The report title must be above the table")
        notes = [unique_cell(ws, text) for text in NOTES]
        if any(n.row <= end_r for n in notes):
            raise ValueError("The notes must be below the table")

        # Three header rows, preserving the original tree and ragged leaves.
        grid = [[None] * 15 for _ in range(3)]
        grid[0][0], grid[0][1], grid[0][11] = STUB, "Undergraduate", "Postbaccalaureate"
        grid[1][1] = "Total"
        for col, label in [(2, "Public"), (5, "Private nonprofit"), (8, "Private for-profit")]:
            grid[1][col] = label
            grid[2][col:col + 3] = ["Total", "4-year", "2-year"]
        for col, label in [(11, "Total"), (12, "Public"), (13, "Private nonprofit"), (14, "Private for-profit")]:
            grid[1][col] = label
        for dr, row in enumerate(grid):
            for dc, target in enumerate(row):
                cell = ws.cell(r + dr, c + dc)
                if cell.data_type == "f" or normalize(cell.value) != normalize(target):
                    errors.append("Wrong header path at " + cell.coordinate)

        def box(dc1, dr1, dc2, dr2):
            return c + dc1, r + dr1, c + dc2, r + dr2

        parents = {box(1, 0, 10, 0), box(11, 0, 14, 0), box(2, 1, 4, 1),
                   box(5, 1, 7, 1), box(8, 1, 10, 1)}
        terminal_merges = {box(0, 0, 0, 2), box(1, 1, 1, 2),
                           *(box(dc, 1, dc, 2) for dc in (11, 12, 13, 14))}
        merge_boxes = set()
        for merge in ws.merged_cells.ranges:
            bounds = tuple(merge.bounds)
            x1, y1, x2, y2 = bounds
            if x1 == x2 and y1 == y2:
                continue
            intersects = not (x2 < c or x1 > end_c or y2 < r or y1 > end_r)
            if intersects:
                merge_boxes.add(bounds)
                if bounds not in parents | terminal_merges:
                    errors.append("Unexpected semantic merge: " + str(merge))
        if not parents <= merge_boxes:
            errors.append("A parent header is not merged exactly over its children")

        report_bounds = (c, r, end_c, end_r)
        accepted_cells = {(title.row, title.column), *((n.row, n.column) for n in notes)}
        accepted_cells |= {(rr, cc) for rr in range(r, end_r + 1) for cc in range(c, end_c + 1)}
        for dr, (label, values) in enumerate(wanted, 3):
            label_cell = ws.cell(r + dr, c)
            if label_cell.data_type == "f" or normalize(label_cell.value) != normalize(label):
                errors.append("Wrong attendance/age row identity at " + label_cell.coordinate)
            for dc, target in enumerate(values, 1):
                cell = ws.cell(r + dr, c + dc)
                if target == "#":
                    if cell.value != "#" or cell.data_type not in ("s", "inlineStr"):
                        errors.append("Expected literal rounded-zero marker at " + cell.coordinate)
                    continue
                try:
                    value = numeric_value(ws, cell, report_bounds, cws)
                    if cell.data_type == "e" or isinstance(value, bool) or not isinstance(value, (int, float, Decimal)):
                        raise ValueError("Expected numeric percentage points")
                    if not math.isfinite(float(value)) or abs(float(value) - target) > 1e-9:
                        raise ValueError("Wrong known-age percentage")
                    if not percentage_point_format(cell.number_format, value):
                        raise ValueError("Display one decimal place without percent scaling")
                except Exception as exc:
                    errors.append(f"{cell.coordinate}: {exc}")
        for cell in occupied(ws):
            if (cell.row, cell.column) not in accepted_cells:
                errors.append("Unexpected nonempty cell outside report: " + cell.coordinate)
        occupied_rows = {rr for rr, cc in accepted_cells}
        occupied_cols = {cc for rr, cc in accepted_cells}
        for row, dim in ws.row_dimensions.items():
            if dim.hidden and row in occupied_rows:
                errors.append("A report row is hidden")
        for dim in ws.column_dimensions.values():
            start = dim.min or 1
            stop = dim.max or start
            if dim.hidden and any(start <= cc <= stop for cc in occupied_cols):
                errors.append("A report column is hidden")
        if len(errors) > 25:
            errors = errors[:25] + ["Further errors omitted"]
    except Exception as exc:
        errors.append(str(exc))
    finally:
        if wb is not None:
            wb.close()
        if cached is not None:
            cached.close()
    return {"hard_task_success": int(not errors), "errors": errors}


def main():
    parser = argparse.ArgumentParser(description="Score the NCES age-distribution workbook")
    parser.add_argument("path")
    args = parser.parse_args()
    result = evaluate(args.path)
    print(json.dumps(result, indent=2))
    return 0 if result["hard_task_success"] == 1 else 1


if __name__ == "__main__":
    sys.exit(main())
