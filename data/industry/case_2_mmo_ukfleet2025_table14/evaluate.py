"""Grade the age profile against the published values preserved in input.xlsx."""
import json
import sys
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

from openpyxl import load_workbook

CASE = Path(__file__).resolve().parent
if __name__ == '__main__':
    sys.path.insert(0, str(CASE.parents[2]))

from scripts.formula_eval import SpreadsheetFormulaEvaluator
from scripts.incoming_case_support import content, numeric, percent_scales

LABELS = ('Country', 'Construction cohort')
METRICS = ('Number', 'Gross tonnage', 'Engine power (kW)')
SHARES = ('All fleet share (%)', 'Known-year fleet share (%)')


def expected_groups():
    with (CASE / 'input.xlsx').open('rb') as stream:
        book = load_workbook(stream, data_only=True, read_only=True)
        try:
            source = book['Table1.4_Original']
            cohorts = tuple(cell.value for cell in source[4][2:-1])
            table = list(source.iter_rows(min_row=5, max_row=25, values_only=True))
        finally:
            book.close()

    def percentage(value, total):
        return float((Decimal(100 * value) / Decimal(total)).quantize(
            Decimal('0.01'), rounding=ROUND_HALF_UP))

    groups = []
    for start in range(0, len(table), len(METRICS)):
        metrics = table[start:start + len(METRICS)]
        country = metrics[0][0]
        total = metrics[0][-1]
        known = total - metrics[0][2]
        values = [tuple(0 if value == '-' else value for value in triple)
                  for triple in zip(*(row[2:-1] for row in metrics))]
        records = list(zip(cohorts, values))
        for label, block in [('Built in 2000 or earlier', values[1:6]),
                             ('Built in 2001 or later', values[6:])]:
            records.append((label, tuple(sum(metric) for metric in zip(*block))))
        groups.append((country, [
            (label, *triple, percentage(triple[0], total),
             None if label == 'Unknown' else percentage(triple[0], known))
            for label, triple in records
        ]))
    return groups


def check_profile(workbook):
    if workbook.sheetnames != ['Fleet_Age_Profile']:
        raise ValueError('Expected a single worksheet named Fleet_Age_Profile.')
    sheet = workbook.active
    filled = content(sheet)
    ends = [cell.row for cell in filled if cell.column == 3 and cell.value == METRICS[0]
            and tuple(sheet.cell(cell.row, col).value for col in range(3, 8)) == METRICS + SHARES]
    if len(ends) != 1:
        raise ValueError('Expected one row of the five metric headers in columns C:G.')
    leaf = ends[0]
    parent = leaf - 1
    if parent < 1 or (sheet.cell(parent, 3).value, sheet.cell(parent, 6).value) != ('Fleet statistics', 'Fleet share'):
        raise ValueError('The parent header must group Fleet statistics and Fleet share.')
    required_merges = {f'C{parent}:E{parent}', f'F{parent}:G{parent}'}
    optional_merges = {f'A{parent}:A{leaf}', f'B{parent}:B{leaf}'}
    for col, label in enumerate(LABELS, 1):
        labels = (sheet.cell(parent, col).value, sheet.cell(leaf, col).value)
        if labels not in ((label, None), (None, label)):
            raise ValueError(f'Expected the header {label} in column {col}.')

    row = leaf + 1
    calculator = SpreadsheetFormulaEvaluator(sheet)
    for country, records in expected_groups():
        required_merges.add(f'A{row}:A{row + len(records) - 1}')
        for index, record in enumerate(records):
            expected = (country if index == 0 else None, *record)
            for column, value in enumerate(expected, 1):
                cell = sheet.cell(row, column)
                actual = calculator.cell(cell.coordinate) if type(value) in (int, float) else cell.value
                matches = numeric(actual, value) if type(value) in (int, float) else actual == value
                if not matches:
                    raise ValueError(f'{cell.coordinate}: expected {value!r}, got {actual!r}.')
                if column >= 6 and value is not None and percent_scales(cell.number_format):
                    raise ValueError(f'{cell.coordinate}: percentage-point values cannot use percent scaling.')
            row += 1

    merges = {str(area) for area in sheet.merged_cells.ranges if area.max_row >= parent}
    if not required_merges <= merges <= required_merges | optional_merges:
        raise ValueError('Incorrect semantic header or country merges.')
    if any(cell.row >= parent and (cell.row >= row or cell.column > 7) for cell in filled):
        raise ValueError('Unexpected data rows or fields outside the report.')
    return row - leaf - 1


def evaluate(candidate):
    """Return the standard benchmark score and a specific failure message."""
    try:
        workbook = load_workbook(candidate, data_only=False, keep_links=False)
        try:
            rows = check_profile(workbook)
        finally:
            workbook.close()
    except Exception as error:
        return {'hard_task_success': 0, 'errors': [str(error) or type(error).__name__]}
    return {'hard_task_success': 1, 'errors': [], 'rows': rows}


if __name__ == '__main__':
    result = evaluate(Path(sys.argv[1]) if len(sys.argv) > 1 else CASE / 'gold_output.xlsx')
    print(json.dumps(result, ensure_ascii=False))
    sys.exit(0 if result['hard_task_success'] else 1)
