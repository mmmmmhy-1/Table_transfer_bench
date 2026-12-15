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

FIELDS = ['hc_all_teachers', 'fte_all_teachers', 'hc_ft_all_teachers', 'fte_ft_all_teachers', 'hc_pt_all_teachers', 'fte_pt_all_teachers', 'hc_all_teachers_without_qts', 'fte_all_teachers_without_qts', 'hc_ft_all_teachers_without_qts', 'fte_ft_all_teachers_without_qts', 'hc_pt_all_teachers_without_qts', 'fte_pt_all_teachers_without_qts', 'hc_teaching_assistants', 'fte_teaching_assistants']
INPUT_PATHS = [('Phase',), ('Governance',), ('School group',), ('Teachers', 'All qualifications', 'All working patterns', 'Headcount'), ('Teachers', 'All qualifications', 'All working patterns', 'FTE'), ('Teachers', 'All qualifications', 'Full-time', 'Headcount'), ('Teachers', 'All qualifications', 'Full-time', 'FTE'), ('Teachers', 'All qualifications', 'Part-time', 'Headcount'), ('Teachers', 'All qualifications', 'Part-time', 'FTE'), ('Teachers', 'Without QTS', 'All working patterns', 'Headcount'), ('Teachers', 'Without QTS', 'All working patterns', 'FTE'), ('Teachers', 'Without QTS', 'Full-time', 'Headcount'), ('Teachers', 'Without QTS', 'Full-time', 'FTE'), ('Teachers', 'Without QTS', 'Part-time', 'Headcount'), ('Teachers', 'Without QTS', 'Part-time', 'FTE'), ('Teaching assistants', 'All working patterns', 'Headcount'), ('Teaching assistants', 'All working patterns', 'FTE')]
OUTPUT_PATHS = [('Phase',), ('Governance',), ('School group',), ('Teachers', 'Qualified', 'All working patterns', 'FTE'), ('Teachers', 'Qualified', 'Full-time', 'FTE'), ('Teachers', 'Qualified', 'Part-time', 'FTE'), ('Teachers', 'Qualified', 'Part-time', 'Headcount'), ('Teachers', 'Qualified', 'Part-time', 'FTE / headcount'), ('Teachers', 'Without QTS', 'All working patterns', 'FTE'), ('Teachers', 'Without QTS', 'Share of all teachers', 'FTE'), ('Teachers', 'All qualifications', 'Part-time share', 'Headcount'), ('Teachers', 'All qualifications', 'Part-time share', 'FTE'), ('Teaching assistants', 'All working patterns', 'FTE'), ('Teaching assistants', 'All working patterns', 'Headcount'), ('Teaching assistants', 'All working patterns', 'FTE / headcount'), ('Teaching assistants', 'Support ratio', 'FTE per 100 qualified teacher FTE')]

import argparse
import hashlib
import json
from pathlib import Path
from openpyxl import load_workbook

HERE = Path(__file__).resolve().parent
INPUT_SHEET = "Workforce source"
OUTPUT_SHEET = "Teacher capacity"
ABS_TOL = Decimal("0.00000001")


def metadata():
    return json.loads((HERE / "metadata.json").read_text(encoding="utf-8"))


def populated(sheet):
    # Sparse cells avoid iterating huge style-only extents.
    return [cell for cell in sheet._cells.values() if cell.value is not None]


def merged_reader(sheet):
    lookup = {}
    for area in sheet.merged_cells.ranges:
        if area.size['rows'] * area.size['columns'] > 2000:
            raise ValueError("Oversized merged region")
        value = sheet.cell(area.min_row, area.min_col).value
        for row in range(area.min_row, area.max_row + 1):
            for col in range(area.min_col, area.max_col + 1):
                lookup[row, col] = value
    return lambda row, col: lookup.get((row, col), sheet.cell(row, col).value)


def locate(sheet):
    anchors = [(cell.row, cell.column) for cell in populated(sheet)
               if cell.value == "Phase" and sheet.cell(cell.row, cell.column + 1).value == "Governance"
               and sheet.cell(cell.row, cell.column + 2).value == "School group"]
    if len(anchors) != 1:
        raise ValueError("Exactly one Phase/Governance/School group header anchor is required")
    return anchors[0]


def compress(values):
    result = []
    for value in values:
        if value is None:
            raise ValueError("A header path has an unexplained blank")
        if not result or result[-1] != value:
            result.append(value)
    return tuple(result)


def read_input(path=None):
    path = Path(path) if path is not None else HERE / "input.xlsx"
    expected_hash = metadata()["integration"]["package_workbook_sha256"]["input.xlsx"]
    if hashlib.sha256(path.read_bytes()).hexdigest() != expected_hash:
        raise ValueError("Input SHA-256 differs from the reviewed source input")
    book = load_workbook(path, data_only=False)
    if book.sheetnames != [INPUT_SHEET]:
        raise ValueError("Unexpected input worksheets")
    sheet = book[INPUT_SHEET]
    top, left = locate(sheet)
    expanded = merged_reader(sheet)
    found = {}
    for col in range(left + 3, left + 17):
        path_key = compress([expanded(row, col) for row in range(top, top + 4)])
        if path_key in found:
            raise ValueError("Duplicate source header path")
        found[path_key] = col
    if set(found) != set(INPUT_PATHS[3:]):
        raise ValueError("Source header hierarchy mismatch")
    records = []
    keys = set()
    for row in range(top + 4, top + 24):
        key = tuple(expanded(row, left + col) for col in range(3))
        if any(type(label) is not str or not label for label in key) or key in keys:
            raise ValueError("Invalid or duplicate source row key")
        keys.add(key)
        fields = {}
        for name, header_path in zip(FIELDS, INPUT_PATHS[3:]):
            cell = sheet.cell(row, found[header_path])
            if cell.data_type == 'f' or type(cell.value) not in (int, float):
                raise ValueError("Source observations must be numeric constants")
            value = Decimal(str(cell.value))
            if not value.is_finite() or value < 0:
                raise ValueError("Invalid source observation")
            fields[name] = value
        records.append((key, fields))
    book.close()
    return records


def expected_records():
    records = []
    for key, source in read_input():
        q_all = source['fte_all_teachers'] - source['fte_all_teachers_without_qts']
        q_ft = source['fte_ft_all_teachers'] - source['fte_ft_all_teachers_without_qts']
        q_pt = source['fte_pt_all_teachers'] - source['fte_pt_all_teachers_without_qts']
        q_hc = source['hc_pt_all_teachers'] - source['hc_pt_all_teachers_without_qts']
        values = [q_all, q_ft, q_pt, q_hc, q_pt / q_hc,
                  source['fte_all_teachers_without_qts'],
                  source['fte_all_teachers_without_qts'] / source['fte_all_teachers'],
                  source['hc_pt_all_teachers'] / source['hc_all_teachers'],
                  source['fte_pt_all_teachers'] / source['fte_all_teachers'],
                  source['fte_teaching_assistants'], source['hc_teaching_assistants'],
                  source['fte_teaching_assistants'] / source['hc_teaching_assistants'],
                  source['fte_teaching_assistants'] * 100 / q_all]
        records.append((key, values))
    return records


def required_merges(keys, top, left):
    # Normalized bounds, independent of where the candidate puts the report.
    areas = set()
    for level in range(4):
        col = 0
        while col < len(OUTPUT_PATHS):
            path = OUTPUT_PATHS[col]
            if level >= len(path):
                col += 1
                continue
            end = col + 1
            while end < len(OUTPUT_PATHS) and OUTPUT_PATHS[end][:level + 1] == path[:level + 1]:
                end += 1
            bottom = 3 if level + 1 == len(path) else level
            if end > col + 1 or bottom > level:
                areas.add((top + level, left + col, top + bottom, left + end - 1))
            col = end
    for column in (0, 1):
        start = 0
        while start < len(keys):
            end = start + 1
            while end < len(keys) and keys[end][:column + 1] == keys[start][:column + 1]:
                end += 1
            if end > start + 1:
                areas.add((top + 4 + start, left + column, top + 3 + end, left + column))
            start = end
    return areas


def evaluate(submission_path):
    book = cached = None
    try:
        records = expected_records()
        book = load_workbook(submission_path, data_only=False)
        cached = load_workbook(submission_path, data_only=True)
        if book.sheetnames != [OUTPUT_SHEET] or book.active.sheet_state != "visible":
            raise ValueError("Exactly one visible worksheet named Teacher capacity is required")
        sheet = book[OUTPUT_SHEET]
        cache = cached[OUTPUT_SHEET]
        cells = populated(sheet)
        if len(cells) > 2000:
            raise ValueError("The submission has too much populated content")
        top, left = locate(sheet)
        bottom, right = top + 23, left + 15
        if any(not (top <= cell.row <= bottom and left <= cell.column <= right) for cell in cells):
            raise ValueError("Unexpected populated cells outside the single report")
        if any(top <= row <= bottom and dim.hidden for row, dim in sheet.row_dimensions.items()):
            raise ValueError("Report rows must be visible")
        for dim in sheet.column_dimensions.values():
            if dim.hidden and dim.min <= right and dim.max >= left:
                raise ValueError("Report columns must be visible")
        actual_merges = {(area.min_row, area.min_col, area.max_row, area.max_col)
                         for area in sheet.merged_cells.ranges
                         if area.min_row != area.max_row or area.min_col != area.max_col}
        if actual_merges != required_merges([key for key, values in records], top, left):
            raise ValueError("Header or row-parent merges do not encode the required hierarchy")
        expanded = merged_reader(sheet)
        for index, expected in enumerate(OUTPUT_PATHS):
            path = compress([expanded(row, left + index) for row in range(top, top + 4)])
            if path != expected:
                raise ValueError("Output column path mismatch at column " + str(index + 1))
        bounds = (top + 4, left + 3, bottom, right)
        for offset, (key, expected_values) in enumerate(records):
            row = top + 4 + offset
            if tuple(expanded(row, left + col) for col in range(3)) != key:
                raise ValueError("Row path/order mismatch at data row " + str(offset + 1))
            for index, expected in enumerate(expected_values):
                cell = sheet.cell(row, left + 3 + index)
                actual = numeric_value(sheet, cell, bounds, cache)
                if type(actual) not in (int, float, Decimal):
                    raise ValueError("A numeric value is required at " + cell.coordinate)
                actual = Decimal(str(actual))
                if not actual.is_finite() or abs(actual - expected) > ABS_TOL:
                    raise ValueError("Value mismatch at " + cell.coordinate)
        return {'hard_task_success': 1, 'score': 1, 'errors': [],
                'checked_records': len(records), 'checked_numeric_cells': len(records) * 13}
    except Exception as error:
        return {'hard_task_success': 0, 'score': 0, 'errors': [str(error)]}
    finally:
        if book is not None:
            book.close()
        if cached is not None:
            cached.close()


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description='Score the single teacher-capacity report')
    parser.add_argument('submission')
    arguments = parser.parse_args()
    result = evaluate(arguments.submission)
    print(json.dumps(result, indent=2))
    raise SystemExit(0 if result['hard_task_success'] else 1)
