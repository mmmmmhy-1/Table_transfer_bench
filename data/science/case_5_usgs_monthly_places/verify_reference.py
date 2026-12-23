"""Recalculate from packaged input, without importing the evaluator for reference calculations."""
import hashlib
import json
import re
from pathlib import Path
from tempfile import TemporaryDirectory

from openpyxl import load_workbook

BASE = Path(__file__).resolve().parent
META = json.loads((BASE/'metadata.json').read_text(encoding='utf-8'))


def recompute(wb):
    records = {}
    for region in ('Indonesia', 'Japan', 'Japan region', 'Philippines'):
        for month in range(1, 13):
            records[region, month] = [0, []]
    for _, _, stamp, event, place, mag, _, _ in list(wb.active.values)[3:]:
        before, comma, suffix = place.rpartition(',')
        key = suffix.strip(), int(stamp[5:7])
        if not comma or key not in records:
            continue
        records[key][0] += 1
        fields = before.split(' ', 4)
        if len(fields) == 5 and fields[0].isdigit() and fields[1] == 'km' and fields[2].isupper() and fields[3] == 'of':
            records[key][1].append((int(fields[0]), stamp, event, fields[4], fields[2], mag))
    result = []
    for (region, month), (count, detailed) in records.items():
        tail = [None]*5
        if detailed:
            distance, stamp, event, town, direction, magnitude = sorted(detailed)[0]
            tail = [event, town, direction, distance, magnitude]
        result.append([region, 'Q'+str(1+(month-1)//3), month, count, len(detailed), count-len(detailed), *tail])
    assert sum(x[3] for x in result) == 126
    return result


def verify():
    for filename, digest in META['integration']['sha256'].items():
        assert hashlib.sha256((BASE/filename).read_bytes()).hexdigest() == digest
    guided = (BASE/'instruction_guided.txt').read_text(encoding='utf-8')
    assert guided.partition('\n\n')[2] == (BASE/'instruction.txt').read_text(encoding='utf-8')
    rows = recompute(load_workbook(BASE/'input.xlsx'))
    book = load_workbook(BASE/'gold_output.xlsx')
    contract = META['rules']['output_contract']
    assert book.sheetnames == [contract['sheet_name']]
    w = book.active
    assert (w.max_row, w.max_column) == (3+len(rows), len(rows[0]))
    assert list(map(list, list(w.values)[:3])) == contract['headers']
    merges = set(contract['header_merges'])
    for j in [0, 1]:
        start = 0
        for end in range(1, len(rows)+1):
            if end == len(rows) or rows[end][:j+1] != rows[start][:j+1]:
                if end > start+1:
                    c = 'AB'[j]
                    merges.add(f'{c}{start+4}:{c}{end+3}')
                start = end
    assert set(map(str, w.merged_cells.ranges)) == merges
    for i, row in enumerate(rows):
        for j, value in enumerate(row):
            if i and j < 2 and rows[i-1][:j+1] == row[:j+1]:
                value = None
            cell = w.cell(i+4, j+1)
            assert cell.value == value and type(cell.value) is type(value), (cell.coordinate, value, cell.value)
    print(len(rows), 'records and', len(merges), 'merge ranges verified')


def regress():
    from evaluate import evaluate
    gold = BASE/'gold_output.xlsx'
    assert evaluate(gold)['hard_task_success'] == 1
    assert evaluate(BASE/'input.xlsx')['hard_task_success'] == 0
    checks = [('shift', None, 1), ('merge', None, 0), ('hide', None, 0), ('remove', None, 0), ('extra', None, 0), ('D4', '=E4+F4', 1), ('D4', "='Place coverage'!E4+F4", 1), ('D16', 1, 0), ('G16', 0, 0), ('D16', None, 0), ('J4', 0, 0), ('D4', '=1/0', 0), ('D4', '=E4+F4 # comment', 0)]
    with TemporaryDirectory() as tmp:
        dest = Path(tmp)/'submission.xlsx'
        for key, val, expected in checks:
            book = load_workbook(gold)
            w = book.active
            if key == 'shift':
                ranges = list(w.merged_cells.ranges)
                for area in ranges:
                    w.unmerge_cells(str(area))
                w.move_range(w.dimensions, rows=2, cols=2)
                for area in ranges:
                    area.shift(col_shift=2, row_shift=2)
                    w.merge_cells(str(area))
            elif key == 'merge':
                w.unmerge_cells(next(str(a) for a in w.merged_cells.ranges if a.min_row == 4))
            elif key == 'hide':
                w.row_dimensions[4].hidden = True
            elif key == 'remove':
                w.delete_rows(5)
            elif key == 'extra':
                book.create_sheet()
            else:
                w[key] = val
            book.save(dest)
            verdict = evaluate(dest)
            assert verdict['hard_task_success'] == expected, (key, val, verdict)
    print(len(checks)+2, 'scoring checks passed')


if __name__ == '__main__':
    verify()
    regress()
