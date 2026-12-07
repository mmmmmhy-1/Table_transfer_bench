"""Evaluate named logical table blocks without fixing their worksheet coordinates."""
import json
import math
import re
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils.cell import coordinate_to_tuple, get_column_letter, range_boundaries

from scripts.formula_eval import SpreadsheetFormulaEvaluator


def equal_value(actual, expected):
    if type(expected) in (int, float):
        return type(actual) in (int, float) and math.isfinite(actual) and math.isclose(
            actual, expected, rel_tol=1e-10, abs_tol=1e-8)
    return actual == expected


def matching_format(actual, expected):
    """Check only the declared precision and Excel percent scaling."""
    # Ignore quoted/escaped literals, bracket directives and styling separators.
    code = re.sub(r'"[^"]*"|\\.|\[[^\]]*\]', '', actual.split(';', 1)[0])
    scale = '%' in code
    if expected == 'percent':
        return scale
    decimals = re.search(r'\.([0#?]+)', code)
    return scale == expected.endswith('%') and bool(decimals) and decimals[1] == expected[2:].rstrip('%')


def _evaluate_sheet(sheet, spec, calculator):
    occupied = {(c.row, c.column): c for c in sheet._cells.values() if c.value is not None}
    ranges = {tuple(range_boundaries(str(m))) for m in sheet.merged_cells.ranges if m.min_row != m.max_row or m.min_col != m.max_col}
    checked = set()
    allowed_merges = set()
    errors = []
    previous_end = 0
    last_col = None
    for block in spec['blocks']:
        anchors = [(r, c) for (r, c), cell in occupied.items() if cell.value == block['title']]
        label = f"{sheet.title}/{block['block_id']}"
        if len(anchors) != 1:
            return errors + [f'{label}: expected one title, found {len(anchors)}']
        row, col = anchors[0]
        if previous_end and row <= previous_end + block.get('min_blank_rows', 0):
            return errors + [f'{label}: section order, overlap or required blank row']
        previous_end = row + block['height'] - 1
        last_col = col

        for address, expected in block['cells'].items():
            rel_row, rel_col = coordinate_to_tuple(address)
            key = row + rel_row - 1, col + rel_col - 1
            checked.add(key)
            cell = occupied.get(key)
            try:
                value = None if cell is None else (
                    calculator.cell(cell.coordinate) if cell.data_type == 'f' else cell.value)
            except Exception as error:
                errors.append(f'{label}!{cell.coordinate}: {error}')
                continue
            if not equal_value(value, expected):
                errors.append(f'{label}!{address}: expected {expected!r}, got {value!r}')
            elif cell and rel_row > block['header_depth'] + 1:
                rule = block['display_formats'].get(str(rel_col))
                if rule and not matching_format(cell.number_format, rule):
                    errors.append(f'{label}!{cell.coordinate}: expected display format {rule}')

        required = set()
        for address in block['required_merges']:
            c1, r1, c2, r2 = range_boundaries(address)
            required.add((c1 + col - 1, r1 + row - 1, c2 + col - 1, r2 + row - 1))
        if not required <= ranges:
            errors.append(f'{label}: missing semantic merges {sorted(required - ranges)}')
        allowed_merges.update(required)
        if block.get('optional_title_merge'):
            allowed_merges.add((col, row, col + block['width'] - 1, row))

    for key, cell in occupied.items():
        if key in checked:
            continue
        row, col = key
        if (row > previous_end and col == last_col and isinstance(cell.value, str)
                and cell.value.startswith(tuple(spec.get('allowed_note_prefixes', ())))):
            allowed_merges.update(merge for merge in ranges if merge[:2] == (col, row) and merge[3] == row)
        else:
            errors.append(f'{sheet.title}!{cell.coordinate}: unexpected populated cell outside contract')
    if ranges - allowed_merges:
        errors.append(f'{sheet.title}: unexpected or cross-block semantic merges')
    return errors


def evaluate_blocks(path, canonical, value_factory=None):
    """Use relative canonical cells after locating each required block title."""
    book = load_workbook(path, keep_links=False)
    cached = load_workbook(path, keep_links=False, data_only=True) if value_factory is None else None
    try:
        sheets = canonical['sheets']
        if book.sheetnames != [spec['name'] for spec in sheets]:
            return ['Sheet names or order mismatch']
        errors = []
        for spec in sheets:
            sheet = book[spec['name']]
            if sheet.sheet_state != 'visible':
                errors.append(f'{sheet.title}: required sheet must be visible')
            calculator = (value_factory(sheet) if value_factory else
                          SpreadsheetFormulaEvaluator(sheet, cached[sheet.title]))
            errors.extend(_evaluate_sheet(sheet, spec, calculator))
        return errors
    finally:
        book.close()
        if cached is not None:
            cached.close()


def blocks_from_snapshot(snapshot, contract):
    """Translate reference snapshot addresses into per-block offsets."""
    sheets = []
    for actual, spec in zip(snapshot['sheets'], contract['sheets'], strict=True):
        if actual['name'] != spec['name']:
            raise ValueError('Reference sheet name mismatch')
        blocks = []
        for block in spec['blocks']:
            start = block['reference_start_row']
            end = start + block['height'] - 1
            cells = {}
            for address, value in actual['cells'].items():
                row, col = coordinate_to_tuple(address)
                if start <= row <= end and col <= block['width']:
                    cells[f'{get_column_letter(col)}{row-start+1}'] = value
            merges = []
            for address in actual['merges']:
                c1, r1, c2, r2 = range_boundaries(address)
                if start <= r1 <= r2 <= end and c2 <= block['width']:
                    if r1 == r2 == start and block.get('optional_title_merge'):
                        continue
                    merges.append(f'{get_column_letter(c1)}{r1-start+1}:{get_column_letter(c2)}{r2-start+1}')
            blocks.append({**block, 'cells': cells, 'required_merges': merges})
        sheets.append({**spec, 'blocks': blocks})
    return {'sheets': sheets}


def evaluate_student_case(path, canonical_path, contract=None):
    """Score block-relative Core or a package's fixed diagnostic snapshot."""
    spec = json.loads(Path(canonical_path).read_text(encoding='utf-8'))
    if contract is not None:
        errors = evaluate_blocks(path, blocks_from_snapshot(spec, contract))
    else:
        errors = []
        book = load_workbook(path, data_only=True, keep_links=False)
        try:
            if book.sheetnames != [s['name'] for s in spec['sheets']]:
                errors.append('Sheet names or order mismatch')
            else:
                for expected in spec['sheets']:
                    sheet = book[expected['name']]
                    values = {c.coordinate: c.value for c in sheet._cells.values() if c.value is not None}
                    if sorted(map(str, sheet.merged_cells.ranges)) != expected['merges']:
                        errors.append(f'{sheet.title}: semantic merge ranges mismatch')
                    if values.keys() != expected['cells'].keys():
                        errors.append(f'{sheet.title}: missing or extra populated cells')
                    for address, value in expected['cells'].items():
                        if not equal_value(values.get(address), value):
                            errors.append(f'{sheet.title}!{address}: incorrect value')
        finally:
            book.close()
    return {'hard_task_success': int(not errors), 'success': not errors, 'errors': errors[:30]}
