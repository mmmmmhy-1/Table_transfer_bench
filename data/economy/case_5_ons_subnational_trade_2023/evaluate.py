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

import argparse
import hashlib
import json
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils.cell import column_index_from_string

BASE = Path(__file__).resolve().parent
SHEET = 'Regional trade reconciliation'
HEADER_MERGES = [range_boundaries(r) for r in (
    'A1:A3 B1:B3 C1:G1 H1:L1 M1:R1 C2:D2 E2:F2 G2:G3 H2:I2 J2:K2 L2:L3 M2:N2 O2:Q2 R2:R3'
).split()]
BODY_MERGES = [(1, 4, 1, 6), (1, 7, 1, 8)]
HEADER = [
    ['Scope', 'Coverage (£m)'] + ['EU'] + [None]*4 + ['Non-EU'] + [None]*4 + ['Worldwide'] + [None]*5,
    [None, None] + ['Goods', None, 'Services', None, 'Balance']*2
    + ['Services', None, 'All trade', None, None, 'Import gap'],
    [None, None] + ['Exports', 'Imports', 'Exports', 'Imports', None]*2
    + ['Exports', 'Imports', 'Exports', 'Imports', 'Balance', None],
]


def expand_merges(sheet):
    result = {(cell.row, cell.column): cell.value for row in sheet for cell in row if cell.value is not None}
    for region in sheet.merged_cells.ranges:
        value = sheet.cell(region.min_row, region.min_col).value
        for row in range(region.min_row, region.max_row + 1):
            for col in range(region.min_col, region.max_col + 1):
                result[row, col] = value
    return result


def source_records():
    """Read the pinned input by complete merged header paths, then join by ITL code."""
    path = BASE / 'input.xlsx'
    metadata = json.loads((BASE / 'metadata.json').read_text(encoding='utf-8'))
    wanted = metadata['integration']['package_workbook_sha256']['input.xlsx']
    if hashlib.sha256(path.read_bytes()).hexdigest() != wanted:
        raise ValueError('The packaged input.xlsx hash does not match metadata')
    book = load_workbook(path, data_only=False)
    if book.sheetnames != ['Trade accounts']:
        raise ValueError('Packaged input must contain Trade accounts only')
    sheet = book['Trade accounts']
    expanded = expand_merges(sheet)
    tables = {}
    for prefix, header_row, width, first_body in [('Partner accounts |', 2, 11, 5), ('Worldwide controls |', 21, 9, 24)]:
        if not str(sheet.cell(header_row - 1, 1).value).startswith(prefix):
            raise ValueError('Missing source account title')
        paths = {col: tuple(expanded.get((row, col)) for row in range(header_row, header_row + 3)) for col in range(4, width + 1)}
        if len(set(paths.values())) != width - 3:
            raise ValueError('Duplicate source header path')
        table = {}
        for row in range(first_body, first_body + 14):
            code, area = sheet.cell(row, 2).value, sheet.cell(row, 3).value
            if not code or code in table:
                raise ValueError('Missing or duplicate ITL code')
            observations = {}
            for col, key in paths.items():
                cell = sheet.cell(row, col)
                if cell.data_type == 'f' or type(cell.value) is bool:
                    raise ValueError('Input observation must be a constant')
                if cell.value is not None and type(cell.value) not in (int, float) and cell.value not in ('[c]', '[z]'):
                    raise ValueError('Unexpected input observation type')
                observations[key] = cell.value
            table[code] = (expanded.get((row, 1)), area, observations)
        tables[prefix] = table
    partners, controls = tables['Partner accounts |'], tables['Worldwide controls |']
    if set(partners) != set(controls):
        raise ValueError('The source account keys do not match one to one')

    matched = {}
    for code, (scope, name, detail) in partners.items():
        other_scope, other_name, control = controls[code]
        if (scope, name) != (other_scope, other_name):
            raise ValueError('Inconsistent ITL labels')
        matched[code] = {**detail, **control}
    book.close()
    england = [k for k in partners if partners[k][0] == 'English regions']
    gb = england + ['TLL', 'TLM']
    groups = [('Allocated', 'England', england), (None, 'Great Britain', gb),
              (None, 'All allocated', gb + ['TLN']),
              ('Unallocated', 'Unknown', ['K99000001']), (None, 'Extra regio', ['K99000003']),
              ('Combined', 'All areas', list(matched))]
    rows = []
    for scope, name, keys in groups:
        def total(sector, market, flow):
            values = [matched[k][sector, market, flow] for k in keys]
            numbers = [v for v in values if type(v) in (int, float)]
            return sum(numbers) if numbers else values[0] if len(keys) == 1 else None

        row = [scope, name]
        published_imports = 0
        for market in ('EU', 'Non-EU'):
            paths = [(s, market, f) for s in ('Goods', 'Services') for f in ('Exports', 'Imports')]
            flows = [total(*p) for p in paths]
            complete = all(type(matched[k][p]) in (int, float) for k in keys for p in paths)
            row.extend(flows)
            row.append(flows[0]-flows[1]+flows[2]-flows[3] if complete else None)
            published_imports += sum(v for v in flows[1::2] if type(v) in (int, float))
        row.extend(total(s, 'Worldwide', f) for s in ('Services', 'All trade') for f in ('Exports', 'Imports'))
        exports, imports = row[-2:]
        row.extend([exports - imports, imports - published_imports])
        rows.append(row)
    return rows


def expected():
    return source_records()


def evaluate(output_path, *args, **kwargs):
    errors = []
    workbook = cache = None
    try:
        wanted = expected()
        path = Path(output_path)
        if not path.is_file() or path.stat().st_size > 20_000_000:
            raise ValueError('Submission must be an .xlsx workbook smaller than 20 MB')
        workbook = load_workbook(path, data_only=False)
        cache = load_workbook(path, data_only=True)
        if workbook.sheetnames != [SHEET] or workbook[SHEET].sheet_state != 'visible':
            raise ValueError('Exactly one worksheet named Regional trade reconciliation is required')
        sheet, cached = workbook[SHEET], cache[SHEET]
        populated = [cell for cell in sheet._cells.values() if cell.value is not None]
        if len(populated) > 1000:
            raise ValueError('Submission has too many populated cells')
        anchors = [(cell.row, cell.column) for cell in populated if cell.value == 'Coverage (£m)']
        if len(anchors) != 1:
            raise ValueError('The report must have exactly one Coverage header')
        top, code_col = anchors[0]
        left, bottom, right = code_col - 1, top + 8, code_col + 16
        if left < 1 or bottom > 1048576 or right > 16384:
            raise ValueError('The Coverage field must follow Scope')
        expected_merges = {(a + left - 1, b + top - 1, c + left - 1, d + top - 1) for a, b, c, d in HEADER_MERGES + BODY_MERGES}
        actual_merges = {tuple(region.bounds) for region in sheet.merged_cells.ranges
                         if (region.min_col != region.max_col or region.min_row != region.max_row)
                         and not (region.max_col < left or region.min_col > right or region.max_row < top or region.min_row > bottom)}
        if actual_merges != expected_merges:
            errors.append('The three-level header or merged scope hierarchy is incorrect')
        for row_offset, row in enumerate(HEADER):
            for col_offset, wanted_value in enumerate(row):
                cell = sheet.cell(top + row_offset, left + col_offset)
                if cell.value != wanted_value or cell.data_type == 'f':
                    errors.append(f'{cell.coordinate}: header label differs')
        bounds = (top + 3, left, bottom, right)
        for row_offset, row in enumerate(wanted, 3):
            for col_offset, expected_value in enumerate(row):
                cell = sheet.cell(top + row_offset, left + col_offset)
                try:
                    actual = numeric_value(sheet, cell, bounds, cached)
                    if expected_value is None:
                        valid = actual is None and cell.value is None
                    elif type(expected_value) is str:
                        valid = type(actual) is str and actual == expected_value and cell.data_type != 'f'
                    else:
                        tolerance = Decimal('1e-8')
                        valid = type(actual) in (int, float, Decimal) and Decimal(str(actual)).is_finite() and abs(Decimal(str(actual)) - Decimal(str(expected_value))) <= tolerance
                    if not valid:
                        errors.append(f'{cell.coordinate}: expected value or type differs')
                except Exception as exc:
                    errors.append(f'{cell.coordinate}: {exc}')
        for cell in populated:
            if not (top <= cell.row <= bottom and left <= cell.column <= right):
                errors.append(f'{cell.coordinate}: content outside the report')
        hidden_rows = any(dimension.hidden and top <= index <= bottom for index, dimension in sheet.row_dimensions.items())
        hidden_columns = False
        for name, dimension in sheet.column_dimensions.items():
            start = dimension.min or column_index_from_string(name)
            stop = dimension.max or start
            if dimension.hidden and not (stop < left or start > right):
                hidden_columns = True
        if hidden_rows or hidden_columns:
            errors.append('Report rows and columns must be visible')
    except Exception as exc:
        errors.append(str(exc))
    finally:
        if workbook is not None:
            workbook.close()
        if cache is not None:
            cache.close()
    success = int(not errors)
    return {'hard_task_success': success, 'score': success, 'errors': errors[:80]}


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description='Evaluate one regional trade reconciliation workbook.')
    parser.add_argument('output', nargs='?', default=str(BASE / 'gold_output.xlsx'))
    args = parser.parse_args()
    result = evaluate(args.output)
    print(json.dumps(result, ensure_ascii=False, indent=2))
    raise SystemExit(0 if result['hard_task_success'] else 1)
