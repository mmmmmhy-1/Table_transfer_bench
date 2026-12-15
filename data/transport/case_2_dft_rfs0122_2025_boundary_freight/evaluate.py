"""Bounded Excel arithmetic for standalone case evaluators.

The parser follows the repository's Tokenizer-based approach, with explicit
Excel number spelling and same-worksheet reference checks.
"""
from decimal import Decimal, ROUND_HALF_UP
import math
import re

from openpyxl.formula import Tokenizer
from openpyxl.utils.cell import range_boundaries


EXCEL_NUMBER = re.compile(r"(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)(?:[Ee][+-]?[0-9]+)?")
EXCEL_REFERENCE = re.compile(r"\$?[A-Za-z]{1,3}\$?[1-9][0-9]{0,6}(?::\$?[A-Za-z]{1,3}\$?[1-9][0-9]{0,6})?")


def numeric_value(sheet, cell, bounds, cached_sheet=None, seen=frozenset()):
    """Read a constant or evaluate supported Excel arithmetic inside bounds.

    Bounds are (first_row, first_column, last_row, last_column). Raw strings,
    booleans and blanks retain their types so the caller can check them.
    """
    if cell.data_type != "f":
        return cell.value
    if cell.coordinate in seen or len(seen) >= 32 or len(cell.value) > 600:
        raise ValueError("Circular or oversized formula")
    tokens = [token for token in Tokenizer(cell.value).items if token.type != "WHITE-SPACE"]
    if len(tokens) > 200:
        raise ValueError("Formula exceeds the token limit")
    position = 0
    visited = seen | {cell.coordinate}

    def number(value):
        if type(value) not in (int, float, Decimal):
            raise ValueError("Arithmetic requires numeric operands")
        result = Decimal(str(value))
        if not result.is_finite():
            raise ValueError("Non-finite numeric result")
        return result

    def reference(text):
        if "!" in text:
            owner, text = text.rsplit("!", 1)
            if owner.startswith("'") and owner.endswith("'"):
                owner = owner[1:-1].replace("''", "'")
            elif not re.fullmatch(r"[^\W\d][\w.]*", owner):
                raise ValueError("Worksheet names with spaces or operators require quotes")
            if owner.casefold() != sheet.title.casefold():
                raise ValueError("Only references to the report worksheet are supported")
        if not EXCEL_REFERENCE.fullmatch(text):
            raise ValueError("Invalid Excel cell reference")
        first_col, first_row, last_col, last_row = range_boundaries(text.replace("$", "").upper())
        top, left, bottom, right = bounds
        if not (top <= first_row <= last_row <= bottom and left <= first_col <= last_col <= right):
            raise ValueError("Formula reference lies outside the report data")
        if (last_row - first_row + 1) * (last_col - first_col + 1) > 5000:
            raise ValueError("Formula range is too large")
        values = [numeric_value(sheet, sheet.cell(row, col), bounds, cached_sheet, visited)
                  for row in range(first_row, last_row + 1)
                  for col in range(first_col, last_col + 1)]
        return values if ":" in text else values[0]

    def consume():
        nonlocal position
        if position >= len(tokens):
            raise ValueError("Incomplete formula")
        token = tokens[position]
        position += 1
        return token

    def expression(minimum=0):
        nonlocal position
        token = consume()
        if token.type == "OPERATOR-PREFIX" and token.value in ("+", "-"):
            result = number(expression(3))
            if token.value == "-":
                result = -result
        elif token.type == "PAREN" and token.subtype == "OPEN":
            result = expression()
            closing = consume()
            if closing.type != "PAREN" or closing.subtype != "CLOSE":
                raise ValueError("Unbalanced parentheses")
        elif token.type == "OPERAND" and token.subtype == "NUMBER":
            if not EXCEL_NUMBER.fullmatch(token.value):
                raise ValueError("Invalid Excel number spelling")
            result = number(Decimal(token.value))
        elif token.type == "OPERAND" and token.subtype == "RANGE":
            result = reference(token.value)
        elif token.type == "FUNC" and token.subtype == "OPEN":
            function = token.value[:-1].upper()
            if function not in ("SUM", "ROUND", "ABS", "MIN", "MAX"):
                raise ValueError("Unsupported function")
            arguments = []
            while position < len(tokens):
                if tokens[position].type == "FUNC" and tokens[position].subtype == "CLOSE":
                    consume()
                    break
                arguments.append(expression())
                separator = consume()
                if separator.type == "FUNC" and separator.subtype == "CLOSE":
                    break
                if separator.type != "SEP" or separator.subtype != "ARG" or separator.value != ",":
                    raise ValueError("Invalid function arguments")
                if position >= len(tokens) or (tokens[position].type == "FUNC"
                                                and tokens[position].subtype == "CLOSE"):
                    raise ValueError("Function arguments must not be empty")
            else:
                raise ValueError("Unclosed function")
            if function == "ROUND":
                if len(arguments) != 2:
                    raise ValueError("ROUND requires two arguments")
                amount, places = map(number, arguments)
                if places != places.to_integral_value() or abs(places) > 12:
                    raise ValueError("ROUND requires an integer precision between -12 and 12")
                result = amount.quantize(Decimal(1).scaleb(-int(places)), rounding=ROUND_HALF_UP)
            elif function == "ABS":
                if len(arguments) != 1:
                    raise ValueError("ABS requires one argument")
                result = abs(number(arguments[0]))
            else:
                flattened = []
                for argument in arguments:
                    if isinstance(argument, list):
                        flattened.extend(number(value) for value in argument if type(value) in (int, float, Decimal))
                    else:
                        flattened.append(number(argument))
                if function == "SUM":
                    result = sum(flattened, Decimal(0))
                elif function == "MIN":
                    result = min(flattened, default=Decimal(0))
                else:
                    result = max(flattened, default=Decimal(0))
        else:
            raise ValueError("Invalid or unsupported Excel expression")

        precedence = {"+": 1, "-": 1, "*": 2, "/": 2}
        while position < len(tokens):
            upcoming = tokens[position]
            if upcoming.type == "OPERATOR-POSTFIX" and upcoming.value == "%":
                consume()
                result = number(result) / 100
                continue
            priority = precedence.get(upcoming.value) if upcoming.type == "OPERATOR-INFIX" else None
            if priority is None or priority < minimum:
                break
            consume()
            operand = number(expression(priority + 1))
            result = number(result)
            if upcoming.value == "+":
                result += operand
            elif upcoming.value == "-":
                result -= operand
            elif upcoming.value == "*":
                result *= operand
            else:
                result /= operand
        return result

    result = number(expression())
    if position != len(tokens):
        raise ValueError("Unexpected formula tokens")
    if cached_sheet is not None:
        cached = cached_sheet[cell.coordinate].value
        if cached is not None and (type(cached) not in (int, float)
                                   or not math.isclose(float(result), cached, rel_tol=1e-10, abs_tol=1e-10)):
            raise ValueError("Formula and stored numeric cache disagree")
    return result


from pathlib import Path
import hashlib
import json
import sys

from openpyxl import load_workbook
from openpyxl.utils.cell import get_column_letter


BASE = Path(__file__).resolve().parent
UK = "K02000001"
ENG = "E92000001"
GB = "K03000001"
NI = "N92000002"
CODE = re.compile(r"[ENSWK][0-9]{8}")
EXPECTED_SHEET = "Boundary freight"
HEADERS = [
    ["Area", "Area code", "Goods lifted (million tonnes)", None, None, None,
     "Goods moved (million tonne-km)", None, None, None, "Average haul (km)", None, None,
     "Largest disclosed external destination", None, None],
    [None, None, "Within scope", "Cross-boundary", None, "Origin total", "Within scope",
     "Cross-boundary", None, "Origin total", "Within scope", "Cross-boundary", None,
     "Destination code", "Goods lifted (million tonnes)", "Share of outbound (%)"],
    [None, None, None, "Outbound", "Inbound", None, None, "Outbound", "Inbound", None,
     None, "Outbound", "Inbound", None, None, None],
]
MERGES = [(1, 1, 3, 1), (1, 2, 3, 2), (1, 3, 1, 6), (1, 7, 1, 10),
          (1, 11, 1, 13), (1, 14, 1, 16), (2, 3, 3, 3), (2, 4, 2, 5),
          (2, 6, 3, 6), (2, 7, 3, 7), (2, 8, 2, 9), (2, 10, 3, 10),
          (2, 11, 3, 11), (2, 12, 2, 13), (2, 14, 3, 14), (2, 15, 3, 15), (2, 16, 3, 16)]


def _decimal(value):
    if type(value) not in (int, float, Decimal):
        raise ValueError("A published control is not numeric")
    answer = Decimal(str(value))
    if not answer.is_finite():
        raise ValueError("Non-finite quantity")
    return answer


def source_facts():
    """Locate the two labelled schedules and reconcile keys, not positions."""
    metadata = json.loads((BASE / "metadata.json").read_text(encoding="utf-8"))
    path = BASE / "input.xlsx"
    digest = hashlib.sha256(path.read_bytes()).hexdigest()
    if digest != metadata["integration"]["input_sha256"]:
        raise ValueError("Pinned input.xlsx SHA-256 mismatch")
    book = load_workbook(path, data_only=False, keep_links=False)
    try:
        if book.sheetnames != ["Freight matrices"]:
            raise ValueError("Unexpected source worksheets")
        sheet = book.active
        tables = {}
        names = {}
        order = None
        for tag in ("Goods lifted (", "Goods moved ("):
            titles = [cell for row in sheet for cell in row
                      if isinstance(cell.value, str) and cell.value.startswith(tag) and "rows =" in cell.value]
            if len(titles) != 1:
                raise ValueError("Cannot uniquely locate a source schedule")
            title = titles[0]
            transposed = "rows = destination, columns = origin" in title.value
            if not transposed and "rows = origin, columns = destination" not in title.value:
                raise ValueError("Unknown matrix axis meaning")
            code_rows = []
            for row in sheet.iter_rows(min_row=title.row + 1, max_row=title.row + 6):
                code_cells = [cell for cell in row if isinstance(cell.value, str) and CODE.fullmatch(cell.value)]
                if len(code_cells) == 15:
                    code_rows.append(code_cells)
            if len(code_rows) != 1:
                raise ValueError("Cannot uniquely locate geography columns")
            column_codes = code_rows[0]
            first_column = min(cell.column for cell in column_codes)
            row_number = column_codes[0].row + 1
            data = {}
            this_order = []
            for row in range(row_number, row_number + 15):
                code = sheet.cell(row, first_column - 1).value
                name = sheet.cell(row, first_column - 2).value
                if not isinstance(code, str) or not CODE.fullmatch(code) or code in this_order:
                    raise ValueError("Invalid or duplicated row geography")
                this_order.append(code)
                names.setdefault(code, name)
                if names[code] != name:
                    raise ValueError("Geography names disagree across schedules")
                for heading in column_codes:
                    key = (heading.value, code) if transposed else (code, heading.value)
                    cell = sheet.cell(row, heading.column)
                    value = cell.value
                    if key in data or cell.data_type == "f":
                        raise ValueError("Duplicate pair or unexpected source formula")
                    if type(value) not in (int, float) and value not in ("[u]", "[low]"):
                        raise ValueError("Unexpected observation type")
                    data[key] = value
            if len(data) != 225 or set(this_order) != {cell.value for cell in column_codes}:
                raise ValueError("Incomplete origin-destination domain")
            if tag.startswith("Goods lifted"):
                order = this_order
            tables[tag] = data
        tonnes, moved = tables["Goods lifted ("], tables["Goods moved ("]
        if tonnes.keys() != moved.keys():
            raise ValueError("Compound-key measures do not match one to one")
        return order, names, tonnes, moved
    finally:
        book.close()


def expected():
    order, names, tonnes, moved = source_facts()
    english = {code for code in order if code.startswith("E12")}
    leaves = english | {"W92000004", "S92000003", NI}
    if len(english) != 9 or len(leaves) != 12:
        raise ValueError("Unexpected disjoint geographic domain")
    membership = {code: {code} for code in leaves}
    membership[ENG] = english
    membership[GB] = leaves - {NI}
    membership[UK] = leaves

    def ratio(numerator, denominator):
        return numerator / denominator if denominator else None

    rows = []
    for code in order:
        local_t, origin_t, destination_t = (_decimal(tonnes[k]) for k in ((code, code), (code, UK), (UK, code)))
        local_m, origin_m, destination_m = (_decimal(moved[k]) for k in ((code, code), (code, UK), (UK, code)))
        out_t, in_t = origin_t - local_t, destination_t - local_t
        out_m, in_m = origin_m - local_m, destination_m - local_m
        eligible = [(destination, _decimal(tonnes[code, destination]))
                    for destination in leaves - membership[code]
                    if type(tonnes[code, destination]) in (int, float)]
        eligible.sort(key=lambda pair: (-pair[1], pair[0]))
        best, amount = eligible[0] if eligible else (None, None)
        rows.append([names[code], code, local_t, out_t, in_t, origin_t,
                     local_m, out_m, in_m, origin_m, ratio(local_m, local_t),
                     ratio(out_m, out_t), ratio(in_m, in_t), best, amount,
                     ratio(amount, out_t) if amount is not None else None])
    return rows


def evaluate(output_path):
    errors = []
    book = cached = None
    try:
        rows = expected()
        output_path = Path(output_path)
        if not output_path.is_file() or output_path.stat().st_size > 12_000_000:
            raise ValueError("Output file is absent or exceeds the size limit")
        book = load_workbook(output_path, data_only=False, keep_links=False)
        cached = load_workbook(output_path, data_only=True, keep_links=False)
        if book.sheetnames != [EXPECTED_SHEET] or book.active.sheet_state != "visible":
            raise ValueError("Exactly one visible worksheet named Boundary freight is required")
        sheet = book[EXPECTED_SHEET]
        populated = [cell for cell in sheet._cells.values() if cell.value is not None]
        if len(populated) > 5000:
            raise ValueError("Too much nonempty report content")
        anchors = [cell for cell in populated
                   if cell.value == "Area" and sheet.cell(cell.row, cell.column + 1).value == "Area code"]
        if len(anchors) != 1:
            raise ValueError("Report header anchor must occur exactly once")
        top, left = anchors[0].row, anchors[0].column
        bottom, right = top + 17, left + 15
        bounds = (top + 3, left, bottom, right)
        expected_merges = {(top + r1 - 1, left + c1 - 1, top + r2 - 1, left + c2 - 1)
                           for r1, c1, r2, c2 in MERGES}
        actual_merges = {(item.min_row, item.min_col, item.max_row, item.max_col)
                         for item in sheet.merged_cells.ranges
                         if item.min_row != item.max_row or item.min_col != item.max_col}
        if actual_merges != expected_merges:
            errors.append("The three-level semantic header merge relationships differ")
        for cell in populated:
            if not (top <= cell.row <= bottom and left <= cell.column <= right):
                errors.append("Unexpected content outside the report: " + cell.coordinate)
        if any(dimension.hidden and top <= row <= bottom for row, dimension in sheet.row_dimensions.items()):
            errors.append("Report rows must not be hidden")
        for dimension in sheet.column_dimensions.values():
            if dimension.hidden and (dimension.min or 1) <= right and (dimension.max or dimension.min or 1) >= left:
                errors.append("Report columns must not be hidden")
        for i, header in enumerate(HEADERS):
            for j, value in enumerate(header):
                if sheet.cell(top + i, left + j).value != value:
                    errors.append("Header label mismatch: " + sheet.cell(top + i, left + j).coordinate)
        for i, row in enumerate(rows):
            for j, wanted in enumerate(row):
                cell = sheet.cell(top + 3 + i, left + j)
                if wanted is None:
                    if cell.value is not None:
                        errors.append("Expected a genuinely blank cell: " + cell.coordinate)
                    continue
                if isinstance(wanted, str):
                    if cell.data_type == "f" or type(cell.value) is not str or cell.value != wanted:
                        errors.append("Text/code mismatch: " + cell.coordinate)
                    continue
                try:
                    actual = numeric_value(sheet, cell, bounds, cached[EXPECTED_SHEET])
                    if type(actual) not in (int, float, Decimal) or not math.isclose(float(actual), float(wanted), rel_tol=1e-10, abs_tol=1e-8):
                        raise ValueError("Numeric value or type mismatch")
                    if j == 15:
                        format_code = re.sub(r'"[^"]*"', "", cell.number_format)
                        if re.search(r"(?<!\\)%", format_code) is None:
                            raise ValueError("Share must use percentage display")
                except Exception as error:
                    errors.append(cell.coordinate + ": " + str(error))
    except Exception as error:
        errors.append(str(error))
    finally:
        if book is not None:
            book.close()
        if cached is not None:
            cached.close()
    return {"hard_task_success": int(not errors), "errors": errors[:30], "error_count": len(errors)}


if __name__ == "__main__":
    if len(sys.argv) != 2:
        raise SystemExit("Usage: python evaluate.py submission.xlsx")
    result = evaluate(sys.argv[1])
    print(json.dumps(result, ensure_ascii=False, indent=2))
    raise SystemExit(0 if result["hard_task_success"] else 1)
