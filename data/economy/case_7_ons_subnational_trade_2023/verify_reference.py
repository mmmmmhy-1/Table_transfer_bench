"""Independent source and reference checks; never writes packaged workbooks.

Input observations are decoded directly from OOXML. This module does not call
expected(), source_records(), expand_merges(), or numeric_value() in evaluate.py.
"""
import argparse
import hashlib
import importlib.util
import json
from fractions import Fraction
from pathlib import Path
from tempfile import TemporaryDirectory
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from openpyxl import load_workbook

BASE = Path(__file__).resolve().parent
NS = {'s': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
TAG = '{' + NS['s'] + '}'
CODES = [f'TL{letter}' for letter in 'CDEFGHIJKLMN'] + ['K99000001', 'K99000003']
OFFICIAL_SHA256 = 'c0850b3226bc79344c72dc41930e0e2393c38c5c09c3f23d0500d8c828783271'


def xml_cells(path):
    with ZipFile(path) as archive:
        strings = []
        if 'xl/sharedStrings.xml' in archive.namelist():
            strings = [''.join(t.text or '' for t in item.findall('.//s:t', NS)) for item in ET.fromstring(archive.read('xl/sharedStrings.xml'))]
        root = ET.fromstring(archive.read('xl/worksheets/sheet1.xml'))
    cells = {}
    for node in root.findall('.//s:sheetData/s:row/s:c', NS):
        if node.find('s:f', NS) is not None:
            raise AssertionError('Source input must not contain formulas')
        kind = node.get('t')
        value = node.find('s:v', NS)
        if kind == 'inlineStr':
            result = ''.join(t.text or '' for t in node.findall('.//s:t', NS))
        elif kind == 's':
            result = strings[int(value.text)]
        elif value is None or value.text is None:
            continue
        elif kind in ('str', 'e'):
            result = value.text
        elif kind == 'b':
            raise AssertionError('Source observation cannot be Boolean')
        else:
            result = Fraction(value.text)
            assert result.denominator == 1, 'Published £ million observations must be integers'
            result = int(result)
        cells[node.get('r')] = result
    return cells


def independently_reconstruct():
    metadata = json.loads((BASE / 'metadata.json').read_text(encoding='utf-8'))
    digest = hashlib.sha256((BASE / 'input.xlsx').read_bytes()).hexdigest()
    assert digest == metadata['integration']['package_workbook_sha256']['input.xlsx'], 'Input hash mismatch'
    cells = xml_cells(BASE / 'input.xlsx')
    observed, names = {}, {}
    partner_columns = {
        'D': ('Goods', 'EU', 'Exports'), 'E': ('Goods', 'EU', 'Imports'),
        'F': ('Goods', 'Non-EU', 'Exports'), 'G': ('Goods', 'Non-EU', 'Imports'),
        'H': ('Services', 'Non-EU', 'Exports'), 'I': ('Services', 'Non-EU', 'Imports'),
        'J': ('Services', 'EU', 'Exports'), 'K': ('Services', 'EU', 'Imports'),
    }
    world_columns = {
        'D': ('All trade', 'Worldwide', 'Exports'), 'E': ('All trade', 'Worldwide', 'Imports'),
        'F': ('Services', 'Worldwide', 'Exports'), 'G': ('Services', 'Worldwide', 'Imports'),
        'H': ('Goods', 'Worldwide', 'Exports'), 'I': ('Goods', 'Worldwide', 'Imports'),
    }
    accounts = []
    for rows, columns in [(range(5, 19), partner_columns), (range(24, 38), world_columns)]:
        seen = []
        for row in rows:
            code, name = cells[f'B{row}'], cells[f'C{row}']
            assert code not in seen, 'Duplicate ITL key'
            seen.append(code)
            assert code not in names or names[code] == name, 'Account names disagree'
            names[code] = name
            for col, path in columns.items():
                value = cells.get(f'{col}{row}')
                if value is not None:
                    observed[(code, *path)] = value
        accounts.append(seen)
    assert accounts[0] == CODES and set(accounts[1]) == set(CODES)
    assert len(observed) == 186
    assert sum(type(value) is int for value in observed.values()) == 185
    assert [value for value in observed.values() if type(value) is str] == ['[z]']

    # Reconstruct directly from source rows. Worldwide rows are in a different order.
    result = []
    for name, rows in zip(('England', 'Great Britain', 'All allocated', 'Unknown', 'Extra regio', 'All areas'),
                          (range(5, 14), range(5, 16), range(5, 17), [17], [18], range(5, 19))):
        controls = [24 + accounts[1].index(cells[f'B{i}']) for i in rows]

        def column(letter, indices):
            values = [cells[f'{letter}{i}'] for i in indices if f'{letter}{i}' in cells]
            if not values:
                return None
            if values == ['[z]']:
                return '[z]'
            return sum(x for x in values if type(x) is int)

        line = [{0: 'Allocated', 3: 'Unallocated', 5: 'Combined'}.get(len(result)), name]
        for a, b, c, d in ('DEJK', 'FGHI'):
            line.extend(column(letter, rows) for letter in (a, b, c, d))
            try:
                net = sum(cells[a+str(i)] + cells[c+str(i)] - cells[b+str(i)] - cells[d+str(i)]
                          for i in rows)
            except KeyError:
                net = None
            line.append(net)
        line.extend(column(letter, controls) for letter in 'FGDE')
        line.append(sum(cells[f'D{i}'] - cells[f'E{i}'] for i in controls))
        line.append(sum(cells[f'E{j}'] - sum(cells[k+str(i)] for k in 'EGIK' if k+str(i) in cells)
                        for i, j in zip(rows, controls)))
        result.append(line)
    assert result[1][6] == -81607 and result[-1][-1] == 6771
    return observed, result


def verify_gold(records, path):
    book = load_workbook(path)
    assert book.sheetnames == ['Regional trade reconciliation']
    w = book.active
    assert (w.max_row, w.max_column) == (9, 18)
    assert set(map(str, w.merged_cells.ranges)) == set(
        'A1:A3 B1:B3 C1:G1 H1:L1 M1:R1 C2:D2 E2:F2 G2:G3 H2:I2 J2:K2 L2:L3 M2:N2 O2:Q2 R2:R3 A4:A6 A7:A8'.split())
    expected = dict(A1='Scope', B1='Coverage (£m)', C1='EU', H1='Non-EU', M1='Worldwide',
                    C2='Goods', E2='Services', G2='Balance', H2='Goods', J2='Services', L2='Balance',
                    M2='Services', O2='All trade', R2='Import gap', Q3='Balance')
    for col in 'CEHJMO':
        expected[col+'3'] = 'Exports'
        expected[chr(ord(col)+1)+'3'] = 'Imports'
    for row in w:
        for cell in row:
            want = expected.get(cell.coordinate) if cell.row <= 3 else records[cell.row-4][cell.column-1]
            assert cell.value == want and type(cell.value) is type(want), (cell.coordinate, want, cell.value)
    book.close()
    discovery = (BASE / 'instruction.txt').read_text(encoding='utf-8')
    guided = (BASE / 'instruction_guided.txt').read_text(encoding='utf-8')
    hints, separator, body = guided.partition('\n\n')
    assert hints.strip() and separator and body == discovery, 'Guided prompt must prepend input hints to Discovery'
    return 162


def verify_official(path, observed):
    assert hashlib.sha256(path.read_bytes()).hexdigest() == OFFICIAL_SHA256, 'Official capture hash mismatch'
    book = load_workbook(path, data_only=True, read_only=True)
    source = {}
    for sector, name in [('All trade', 'Table 1 Total Trade'), ('Goods', 'Table 2 Trade in Goods (TiG)'), ('Services', 'Table 3 Trade in Services (TiS)'), ('Goods', 'Table 8 TiG Country Splits'), ('Services', 'Table 9 TiS Country Splits')]:
        for row in book[name].iter_rows(min_row=7, values_only=True):
            if row[1] == 'ITL1' and row[2] in CODES and row[4] == 'All industries' and row[5] in ('Worldwide', 'EU', 'Non-EU'):
                key = (row[2], sector, row[5], row[6])
                assert key not in source
                source[key] = row[14]
    book.close()
    assert source == observed, 'Official source and input differ'
    return len(source)


def check_evaluator():
    spec = importlib.util.spec_from_file_location('trade_evaluator', BASE/'evaluate.py')
    scorer = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(scorer)
    gold = BASE/'gold_output.xlsx'
    checks = []
    with TemporaryDirectory() as temp:
        out = Path(temp)/'submission.xlsx'
        for mode in ('gold', 'shift', 'formula', 'qualified', 'swap', 'double', 'zero', 'marker',
                     'hidden', 'merge', 'comment', 'division', 'partial', 'control', 'missing'):
            book = load_workbook(gold)
            w = book.active
            if mode == 'shift':
                ranges = list(w.merged_cells.ranges)
                for area in ranges:
                    w.unmerge_cells(str(area))
                w.move_range('A1:R9', rows=2, cols=2)
                for area in ranges:
                    area.shift(col_shift=2, row_shift=2)
                    w.merge_cells(str(area))
            elif mode == 'formula':
                w['G5'] = '=SUM(C5,E5)-D5-F5'
            elif mode == 'qualified':
                w['Q5'] = "='Regional trade reconciliation'!$O5-P$5"
            elif mode == 'swap':
                for r in range(4, 10):
                    for i, j in [(5, 10), (6, 11)]:
                        x, y = w.cell(r, i), w.cell(r, j)
                        x.value, y.value = y.value, x.value
                    if r <= 6:
                        for start in (3, 8):
                            a, b, c, d = [w.cell(r, start+i).value for i in range(4)]
                            w.cell(r, start+4).value = a-b+c-d
                assert w['G5'].value == 25296 and w['G5'].value + w['L5'].value == w['Q5'].value
            elif mode == 'double':
                w['P9'] = sum(w[f'P{i}'].value for i in range(4, 9))
            elif mode == 'zero':
                w['E7'] = 0
            elif mode == 'marker':
                w['M7'] = None
            elif mode == 'hidden':
                w.row_dimensions[7].hidden = True
            elif mode == 'merge':
                w.unmerge_cells('E2:F2')
            elif mode == 'comment':
                w['Q5'] = '=O5-P5 # check'
            elif mode == 'division':
                w['Q5'] = '=1/0'
            elif mode == 'partial':
                w['G9'] = '=C9-D9+E9-F9'
            elif mode == 'control':
                w['R9'] = 0
            elif mode == 'missing':
                w['R4'] = None
            book.save(out)
            book.close()
            result = scorer.evaluate(out)
            assert result['hard_task_success'] == int(mode in ('gold', 'shift', 'formula', 'qualified')), (mode, result)
            checks.append(mode)
    return checks


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--output', type=Path, default=BASE / 'gold_output.xlsx')
    parser.add_argument('--official', type=Path, help='Optional downloaded official 2016–2023 source workbook')
    parser.add_argument('--check-evaluator', action='store_true')
    args = parser.parse_args()
    observed, records = independently_reconstruct()
    result = {'status': 'PASS', 'independent_gold_cells': verify_gold(records, args.output), 'source_observations': len(observed), 'numeric_observations': 185, 'marker_observations': 1}
    if args.official:
        result['official_cells_compared'] = verify_official(args.official, observed)
    if args.check_evaluator:
        result['evaluator_checks'] = check_evaluator()
        result['evaluator_check_count'] = len(result['evaluator_checks'])
    print(json.dumps(result, indent=2))


if __name__ == '__main__':
    main()
