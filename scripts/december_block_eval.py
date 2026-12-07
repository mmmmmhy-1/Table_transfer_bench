"""Score imported workbook contracts using semantic block anchors."""
import json
import re
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils.cell import range_boundaries

from scripts.formula_eval import SpreadsheetFormulaEvaluator
from scripts.table_block_eval import equal_value, matching_format


def assess(sheet, expected, calculator):
    occupied = {(c.row, c.column): c for c in sheet._cells.values() if c.value is not None}
    checked = set()
    allowed_merges = set()
    required_merges = set()
    boxes = []
    errors = []
    for block in expected['blocks']:
        label = block['anchor']
        if block.get('fixed'):
            row, col = 1, 1
        else:
            matches = [(r, c) for (r, c), cell in occupied.items() if cell.value == label]
            if len(matches) != 1:
                return [f'Expected one anchor for {label!r}, found {len(matches)}']
            row, col = matches[0]
        height, width = block['height'], block['width']
        box = row, col, row + height - 1, col + width - 1
        if boxes:
            top, left, bottom, right = boxes[0]
            below = row >= bottom + 2
            beside = col >= right + 2
            if not (below or block.get('allow_side') and beside):
                errors.append(f'{label}: keep a blank row below or permitted blank column beside the main table')
        boxes.append(box)
        for i, j, want, number_format, indent in block['cells']:
            position = row + i, col + j
            checked.add(position)
            cell = occupied.get(position)
            try:
                got = calculator.cell(cell.coordinate) if cell and cell.data_type == 'f' else (
                    cell.value if cell else None)
            except Exception as error:
                errors.append(f'{label}, relative cell {i+1},{j+1}: {error}')
                continue
            if cell and (i, j) in block.get('year_headers', []):
                if type(got) in (int, float, str) and str(got).removesuffix('.0') == str(want):
                    got = want
            if (number_format == '0.000' and block.get('rounded_duration') and
                    type(got) in (int, float) and type(want) in (int, float)):
                matches = abs(got - want) <= 0.000500000001
            else:
                matches = equal_value(got, want)
            if not matches:
                errors.append(f'{label}, relative cell {i+1},{j+1}: expected {want!r}, got {got!r}')
            elif number_format and not matching_format(cell.number_format, number_format):
                errors.append(f'{cell.coordinate}: expected display format {number_format}')
            elif indent is not None and cell.alignment.indent != indent:
                errors.append(f'{cell.coordinate}: expected semantic indentation {indent}')
        for address in block['required_merges']:
            c1, r1, c2, r2 = range_boundaries(address)
            required_merges.add((c1 + col - 1, r1 + row - 1, c2 + col - 1, r2 + row - 1))
        if block.get('optional_title_merge'):
            allowed_merges.add((col, row, col + width - 1, row))
    actual_merges = {range_boundaries(str(m)) for m in sheet.merged_cells.ranges
                     if m.min_row != m.max_row or m.min_col != m.max_col}
    if required_merges - actual_merges:
        errors.append('Missing semantic merges')
    if actual_merges - required_merges - allowed_merges:
        errors.append('Unexpected or cross-block merges')
    if occupied.keys() - checked:
        errors.append('Unexpected populated cells outside required records')
    return errors


def evaluate_import(case, path):
    """Use explicit, versioned reference data and a safe formula evaluator."""
    try:
        expected = json.loads((Path(case) / 'gold_canonical.json').read_text(encoding='utf-8'))
        book = load_workbook(path, keep_links=False)
        try:
            if book.sheetnames != [expected['sheet']] or book.active.sheet_state != 'visible':
                errors = ['Expected exactly the declared visible worksheet']
            else:
                errors = assess(book.active, expected, SpreadsheetFormulaEvaluator(book.active))
        finally:
            book.close()
    except Exception as error:
        errors = [str(error) or type(error).__name__]
    return {'hard_task_success': int(not errors), 'errors': errors[:30]}
