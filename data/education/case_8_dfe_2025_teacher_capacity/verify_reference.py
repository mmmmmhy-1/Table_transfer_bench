"""Independent DfE source proof, exact arithmetic, and evaluator regressions."""
FIELDS = ['hc_all_teachers', 'fte_all_teachers', 'hc_ft_all_teachers', 'fte_ft_all_teachers', 'hc_pt_all_teachers', 'fte_pt_all_teachers', 'hc_all_teachers_without_qts', 'fte_all_teachers_without_qts', 'hc_ft_all_teachers_without_qts', 'fte_ft_all_teachers_without_qts', 'hc_pt_all_teachers_without_qts', 'fte_pt_all_teachers_without_qts', 'hc_teaching_assistants', 'fte_teaching_assistants']
INPUT_PATHS = [('Phase',), ('Governance',), ('School group',), ('Teachers', 'All qualifications', 'All working patterns', 'Headcount'), ('Teachers', 'All qualifications', 'All working patterns', 'FTE'), ('Teachers', 'All qualifications', 'Full-time', 'Headcount'), ('Teachers', 'All qualifications', 'Full-time', 'FTE'), ('Teachers', 'All qualifications', 'Part-time', 'Headcount'), ('Teachers', 'All qualifications', 'Part-time', 'FTE'), ('Teachers', 'Without QTS', 'All working patterns', 'Headcount'), ('Teachers', 'Without QTS', 'All working patterns', 'FTE'), ('Teachers', 'Without QTS', 'Full-time', 'Headcount'), ('Teachers', 'Without QTS', 'Full-time', 'FTE'), ('Teachers', 'Without QTS', 'Part-time', 'Headcount'), ('Teachers', 'Without QTS', 'Part-time', 'FTE'), ('Teaching assistants', 'All working patterns', 'Headcount'), ('Teaching assistants', 'All working patterns', 'FTE')]
OUTPUT_PATHS = [('Phase',), ('Governance',), ('School group',), ('Teachers', 'Qualified', 'All working patterns', 'FTE'), ('Teachers', 'Qualified', 'Full-time', 'FTE'), ('Teachers', 'Qualified', 'Part-time', 'FTE'), ('Teachers', 'Qualified', 'Part-time', 'Headcount'), ('Teachers', 'Qualified', 'Part-time', 'FTE / headcount'), ('Teachers', 'Without QTS', 'All working patterns', 'FTE'), ('Teachers', 'Without QTS', 'Share of all teachers', 'FTE'), ('Teachers', 'All qualifications', 'Part-time share', 'Headcount'), ('Teachers', 'All qualifications', 'Part-time share', 'FTE'), ('Teaching assistants', 'All working patterns', 'FTE'), ('Teaching assistants', 'All working patterns', 'Headcount'), ('Teaching assistants', 'All working patterns', 'FTE / headcount'), ('Teaching assistants', 'Support ratio', 'FTE per 100 qualified teacher FTE')]

SNAPSHOT = {'fields': ['hc_all_teachers', 'fte_all_teachers', 'hc_ft_all_teachers', 'fte_ft_all_teachers', 'hc_pt_all_teachers', 'fte_pt_all_teachers', 'hc_all_teachers_without_qts', 'fte_all_teachers_without_qts', 'hc_ft_all_teachers_without_qts', 'fte_ft_all_teachers_without_qts', 'hc_pt_all_teachers_without_qts', 'fte_pt_all_teachers_without_qts', 'hc_teaching_assistants', 'fte_teaching_assistants'], 'records': [{'csv_record': 1, 'source_group': 'Total state-funded schools', 'input_key': ['All phases', 'All governance', 'All schools'], 'source_values': ['512039', '466372.34', '382282', '382741.64', '129757', '83630.71', '16760', '14652.84', '12444', '12451.09', '4316', '2201.76', '410120', '295182.85']}, {'csv_record': 2, 'source_group': 'State-funded nursery and primary', 'input_key': ['Nursery and primary', 'All governance', 'All schools'], 'source_values': ['239071', '212798.86', '169226', '169530.15', '69845', '43268.71', '5125', '4456.63', '3707', '3710.43', '1418', '746.19', '276887', '187154.94']}, {'csv_record': 3, 'source_group': 'LA maintained nursery and primary', 'input_key': ['Nursery and primary', 'LA maintained', 'All schools'], 'source_values': ['123670', '109343.02', '85847', '85991.8', '37823', '23351.22', '2219', '1882.16', '1525', '1526.38', '694', '355.77', '144300', '97637.99']}, {'csv_record': 4, 'source_group': 'LA maintained nursery', 'input_key': ['Nursery and primary', 'LA maintained', 'Nursery'], 'source_values': ['1214', '1072.51', '802', '808.63', '412', '263.88', '22', '18.04', '11', '11.2', '11', '6.84', '3172', '2407.83']}, {'csv_record': 5, 'source_group': 'LA maintained primary', 'input_key': ['Nursery and primary', 'LA maintained', 'Primary'], 'source_values': ['122456', '108270.51', '85045', '85183.17', '37411', '23087.34', '2197', '1864.12', '1514', '1515.18', '683', '348.93', '141128', '95230.16']}, {'csv_record': 6, 'source_group': 'Primary academies', 'input_key': ['Nursery and primary', 'Academies', 'All schools'], 'source_values': ['115401', '103455.84', '83379', '83538.35', '32022', '19917.49', '2906', '2574.47', '2182', '2184.05', '724', '390.42', '132586', '89516.95']}, {'csv_record': 7, 'source_group': 'Primary converter academy', 'input_key': ['Nursery and primary', 'Academies', 'Converter academy'], 'source_values': ['84695', '75233.98', '59643', '59765.84', '25053', '15468.14', '1823', '1570.23', '1283', '1284.19', '540', '286.04', '98397', '64820.79']}, {'csv_record': 8, 'source_group': 'Primary sponsor led academy', 'input_key': ['Nursery and primary', 'Academies', 'Sponsor led academy'], 'source_values': ['26345', '24167.37', '20221', '20250.94', '6124', '3916.42', '897', '839.49', '756', '756.74', '141', '82.76', '29723', '21278.76']}, {'csv_record': 9, 'source_group': 'Primary free school', 'input_key': ['Nursery and primary', 'Academies', 'Free school'], 'source_values': ['4361', '4054.5', '3516', '3521.57', '845', '532.92', '186', '164.74', '143', '143.12', '43', '21.62', '4466', '3417.41']}, {'csv_record': 10, 'source_group': 'State-funded secondary', 'input_key': ['Secondary', 'All governance', 'All schools'], 'source_values': ['234387', '218542.91', '184582', '184687.4', '49804', '33855.51', '7959', '6977.48', '6070', '6071.95', '1890', '905.53', '65572', '53438.93']}, {'csv_record': 11, 'source_group': 'LA maintained secondary', 'input_key': ['Secondary', 'LA maintained', 'All schools'], 'source_values': ['40500', '37684.88', '31791', '31803.46', '8709', '5881.42', '1202', '1001.38', '851', '851', '351', '150.38', '12422', '9974.4']}, {'csv_record': 12, 'source_group': 'Secondary academies', 'input_key': ['Secondary', 'Academies', 'All schools'], 'source_values': ['193887', '180858.03', '152791', '152883.94', '41095', '27974.09', '6757', '5976.1', '5219', '5220.95', '1539', '755.15', '53150', '43464.53']}, {'csv_record': 13, 'source_group': 'Secondary converter academy', 'input_key': ['Secondary', 'Academies', 'Converter academy'], 'source_values': ['127504', '117623.86', '96764', '96820.5', '30740', '20803.36', '3748', '3186.06', '2681', '2683.3', '1067', '502.76', '33353', '26416.23']}, {'csv_record': 14, 'source_group': 'Secondary sponsor led academy', 'input_key': ['Secondary', 'Academies', 'Sponsor led academy'], 'source_values': ['50861', '48466.95', '43025', '43044.75', '7836', '5422.2', '2226', '2077.44', '1902', '1902.49', '324', '174.94', '15815', '13577.92']}, {'csv_record': 15, 'source_group': 'Secondary free school', 'input_key': ['Secondary', 'Academies', 'Free school'], 'source_values': ['13788', '13103.66', '11524', '11530.78', '2263', '1572.88', '652', '591.85', '527', '527.16', '125', '64.69', '3619', '3153.05']}, {'csv_record': 16, 'source_group': 'Secondary UTC or studio school', 'input_key': ['Secondary', 'Academies', 'UTC or studio school'], 'source_values': ['1734', '1663.57', '1477', '1487.91', '256', '175.65', '131', '120.76', '108', '108', '23', '12.76', '363', '317.32']}, {'csv_record': 17, 'source_group': 'State-funded special or PRU', 'input_key': ['Special or PRU', 'All governance', 'All schools'], 'source_values': ['32394', '30277.13', '25842', '25872.12', '6552', '4405.01', '3004', '2807.57', '2495', '2495.93', '508', '311.64', '64252', '52105.16']}, {'csv_record': 18, 'source_group': 'LA maintained special or PRU', 'input_key': ['Special or PRU', 'LA maintained', 'All schools'], 'source_values': ['16481', '15307.58', '12869', '12883.81', '3612', '2423.77', '1282', '1189.4', '1049', '1049.58', '232', '139.82', '35011', '27941.99']}, {'csv_record': 19, 'source_group': 'Special and PRU academies', 'input_key': ['Special or PRU', 'Academies', 'All schools'], 'source_values': ['15913', '14969.55', '12973', '12988.31', '2940', '1981.24', '1722', '1618.17', '1446', '1446.35', '276', '171.82', '29241', '24163.17']}, {'csv_record': 20, 'source_group': 'Centrally employed', 'input_key': ['Centrally employed', 'Local authorities', 'All staff'], 'source_values': ['6187', '4753.44', '2632', '2651.96', '3555', '2101.48', '672', '411.17', '172', '172.77', '500', '238.4', '3409', '2483.81']}]}
INPUT_MERGES = {(31, 1, 31, 17), (4, 16, 4, 17), (30, 1, 30, 17), (17, 1, 23, 1), (6, 6, 6, 7), (6, 16, 7, 16), (19, 2, 23, 2), (9, 1, 16, 1), (1, 1, 1, 17), (4, 3, 7, 3), (6, 4, 6, 5), (6, 8, 6, 9), (6, 10, 6, 11), (4, 4, 4, 15), (24, 1, 26, 1), (6, 17, 7, 17), (13, 2, 16, 2), (5, 4, 5, 9), (2, 1, 2, 17), (4, 1, 7, 1), (5, 10, 5, 15), (6, 12, 6, 13), (10, 2, 12, 2), (4, 2, 7, 2), (6, 14, 6, 15), (29, 1, 29, 17), (5, 16, 5, 17)}
GOLD_MERGES = {(21, 1, 23, 1), (2, 9, 2, 10), (3, 14, 4, 14), (1, 1, 4, 1), (1, 3, 4, 3), (2, 4, 2, 8), (3, 13, 4, 13), (14, 1, 20, 1), (7, 2, 9, 2), (6, 1, 13, 1), (1, 2, 4, 2), (10, 2, 13, 2), (16, 2, 20, 2), (1, 13, 1, 16), (2, 11, 2, 12), (3, 16, 4, 16), (1, 4, 1, 12), (3, 15, 4, 15), (3, 6, 3, 8), (2, 13, 2, 15), (3, 11, 3, 12)}

import argparse
import csv
from fractions import Fraction
import hashlib
import importlib.util
import json
from pathlib import Path
import re
from tempfile import TemporaryDirectory
from xml.etree import ElementTree as ET
from zipfile import ZipFile

HERE = Path(__file__).resolve().parent
NS = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'


def address_parts(address):
    match = re.fullmatch(r'([A-Z]+)([1-9][0-9]*)', address)
    if match is None:
        raise ValueError('Invalid cell address: ' + address)
    column = 0
    for letter in match[1]:
        column = 26 * column + ord(letter) - 64
    return int(match[2]), column


def as_address(row, column):
    letters = ''
    while column:
        column, digit = divmod(column - 1, 26)
        letters = chr(digit + 65) + letters
    return letters + str(row)


def xml_grid(path):
    """Read stored XML values directly: no openpyxl or evaluator parsing."""
    with ZipFile(path) as archive:
        strings = []
        if 'xl/sharedStrings.xml' in archive.namelist():
            strings = [''.join(node.itertext()) for node in
                       ET.fromstring(archive.read('xl/sharedStrings.xml')).findall(NS + 'si')]
        tree = ET.fromstring(archive.read('xl/worksheets/sheet1.xml'))
        cells = {}
        for cell in tree.iter(NS + 'c'):
            raw = cell.findtext(NS + 'v')
            kind = cell.get('t')
            if kind == 'inlineStr':
                value = ''.join(cell.find(NS + 'is').itertext())
            elif kind == 's':
                value = strings[int(raw)]
            elif kind in ('str', 'e'):
                value = raw
            elif kind == 'b':
                value = raw == '1'
            elif raw is not None:
                value = Fraction(raw)
            else:
                value = None
            cells[address_parts(cell.get('r'))] = value
        merges = []
        for node in tree.iter(NS + 'mergeCell'):
            first, last = node.get('ref').split(':')
            a, b = address_parts(first), address_parts(last)
            merges.append((a[0], a[1], b[0], b[1]))
        expanded = dict(cells)
        for top, left, bottom, right in merges:
            for row in range(top, bottom + 1):
                for col in range(left, right + 1):
                    expanded[row, col] = cells[top, left]
        return cells, expanded, set(merges)


def independent_answer(source_strings):
    """Integer hundredths for FTE; exact rational arithmetic for every rate."""
    n = []
    for field, value in zip(FIELDS, source_strings):
        if field.startswith('fte_'):
            scaled = Fraction(value) * 100
            assert scaled.denominator == 1
            n.append(scaled.numerator)
        else:
            n.append(int(value))
    all_h, all_f, full_h, full_f, part_h, part_f, unq_h, unq_f, unq_full_h, unq_full_f, unq_part_h, unq_part_f, ta_h, ta_f = n
    qualified = all_f - unq_f
    qualified_full = full_f - unq_full_f
    qualified_part = part_f - unq_part_f
    qualified_part_h = part_h - unq_part_h
    return [Fraction(qualified, 100), Fraction(qualified_full, 100),
            Fraction(qualified_part, 100), Fraction(qualified_part_h),
            Fraction(qualified_part, 100 * qualified_part_h),
            Fraction(unq_f, 100), Fraction(unq_f, all_f),
            Fraction(part_h, all_h), Fraction(part_f, all_f),
            Fraction(ta_f, 100), Fraction(ta_h), Fraction(ta_f, 100 * ta_h),
            Fraction(100 * ta_f, qualified)]


def verify_official_csv(path, meta):
    assert hashlib.sha256(path.read_bytes()).hexdigest() == meta['source']['source_sha256'], 'Official download hash mismatch'
    with path.open(encoding='utf-8-sig', newline='') as stream:
        selected = [(index, row) for index, row in enumerate(csv.DictReader(stream), 1)
                    if row['time_period'] == '202526' and row['geographic_level'] == 'National']
    assert len(selected) == 20
    for (index, row), record in zip(selected, SNAPSHOT['records']):
        assert index == record['csv_record']
        assert row['establishment_type_group'] == record['source_group']
        assert [row[field] for field in FIELDS] == record['source_values']
    return 280


def validate_reference():
    meta = json.loads((HERE / 'metadata.json').read_text(encoding='utf-8'))
    excerpt_digest = hashlib.sha256(json.dumps(SNAPSHOT, ensure_ascii=False, sort_keys=True,
                                               separators=(',', ':')).encode('utf-8')).hexdigest()
    assert excerpt_digest == meta['source']['selected_excerpt_sha256'], 'Embedded official excerpt digest mismatch'
    for name, expected in meta['integration']['package_workbook_sha256'].items():
        assert hashlib.sha256((HERE / name).read_bytes()).hexdigest() == expected, name + ' hash mismatch'
    input_raw, source, input_merges = xml_grid(HERE / 'input.xlsx')
    gold_raw, gold, gold_merges = xml_grid(HERE / 'gold_output.xlsx')
    # Compare decoded hierarchy independently at the reference placement.
    for column, path in enumerate(INPUT_PATHS, 1):
        observed = []
        for row in range(4, 8):
            value = source.get((row, column))
            if not observed or value != observed[-1]:
                observed.append(value)
        assert tuple(observed) == path, ('input header', column, observed)
    for column, path in enumerate(OUTPUT_PATHS, 1):
        observed = []
        for row in range(1, 5):
            value = gold.get((row, column))
            if not observed or value != observed[-1]:
                observed.append(value)
        assert tuple(observed) == path, ('output header', column, observed)
    assert input_merges == INPUT_MERGES, 'Input merge regions changed'
    assert gold_merges == GOLD_MERGES, 'Output merge regions changed'
    input_count = gold_count = 0
    for offset, record in enumerate(SNAPSHOT['records']):
        input_row, output_row = offset + 8, offset + 5
        for col, label in enumerate(record['input_key'], 1):
            assert source[input_row, col] == label, ('source key', input_row, col)
            assert gold[output_row, col] == label, ('gold key', output_row, col)
        for col, raw in enumerate(record['source_values'], 4):
            value = source[input_row, col]
            assert type(value) is Fraction and value == Fraction(raw), ('source observation', input_row, col)
            input_count += 1
        answers = independent_answer(record['source_values'])
        for col, answer in enumerate(answers, 4):
            value = gold[output_row, col]
            assert type(value) is Fraction and abs(value - answer) <= Fraction(1, 100_000_000), ('gold answer', output_row, col)
            gold_count += 1
    assert len([value for (row, col), value in input_raw.items() if 8 <= row <= 27 and 4 <= col <= 17 and value is not None]) == 280
    assert len([value for (row, col), value in gold_raw.items() if 5 <= row <= 24 and 4 <= col <= 16 and value is not None]) == 260
    discovery = (HERE / 'instruction.txt').read_text(encoding='utf-8')
    guided = (HERE / 'instruction_guided.txt').read_text(encoding='utf-8')
    assert guided.endswith(discovery), 'Guided must end with the exact Discovery text'
    return meta, {'source_observations_verified': input_count, 'output_numeric_cells_verified': gold_count,
                  'input_merge_regions': len(input_merges), 'output_merge_regions': len(gold_merges),
                  'official_excerpt_sha256': excerpt_digest}


def rewrite_workbook(source, target, edits=None, transform=None):
    """Controlled ZIP/XML mutations for evaluator boundary checks."""
    edits = edits or {}
    with ZipFile(source) as archive, ZipFile(target, 'w') as out:
        for info in archive.infolist():
            data = archive.read(info.filename)
            if info.filename == 'xl/worksheets/sheet1.xml':
                root = ET.fromstring(data)
                rows = root.find(NS + 'sheetData')
                for address, (kind, value) in edits.items():
                    cell = next((c for c in root.iter(NS + 'c') if c.get('r') == address), None)
                    if cell is None:
                        row_no, col = address_parts(address)
                        row = next((r for r in rows if r.get('r') == str(row_no)), None)
                        if row is None:
                            row = ET.SubElement(rows, NS + 'row', {'r': str(row_no)})
                        cell = ET.SubElement(row, NS + 'c', {'r': address})
                    for child in list(cell):
                        cell.remove(child)
                    cell.attrib.pop('t', None)
                    if kind == 'formula':
                        ET.SubElement(cell, NS + 'f').text = str(value).removeprefix('=')
                    elif kind == 'text':
                        cell.set('t', 'inlineStr')
                        ET.SubElement(ET.SubElement(cell, NS + 'is'), NS + 't').text = str(value)
                    elif kind == 'bool':
                        cell.set('t', 'b')
                        ET.SubElement(cell, NS + 'v').text = '1' if value else '0'
                    elif kind == 'number':
                        ET.SubElement(cell, NS + 'v').text = str(value)
                    elif kind != 'blank':
                        raise AssertionError(kind)
                if transform is not None:
                    transform(root)
                data = ET.tostring(root, encoding='utf-8')
            out.writestr(info, data)


def evaluator_checks():
    spec = importlib.util.spec_from_file_location('dfe_capacity_evaluator', HERE / 'evaluate.py')
    evaluator = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(evaluator)
    source = HERE / 'gold_output.xlsx'
    checks = []
    with TemporaryDirectory(prefix='dfe_capacity_checks_') as directory:
        target = Path(directory) / 'submission.xlsx'
        def check(name, expected, edits=None, transform=None):
            rewrite_workbook(source, target, edits, transform)
            result = evaluator.evaluate(target)
            assert result['hard_task_success'] == expected, (name, result)
            checks.append(name)
        check('reference', 1)
        check('uncached_direct_formula', 1, {'P5': ('formula', '=(M5/D5)*100')})
        check('uncached_SUM_and_absolute_reference', 1, {'P5': ('formula', 'SUM($M$5)/$D$5*100')})
        check('quoted_same_sheet_reference', 1, {'P5': ('formula', "'Teacher capacity'!M5/'Teacher capacity'!D5*100")})
        check('equivalent_ROUND', 1, {'P5': ('formula', 'ROUND(M5/D5*100,10)')})
        def all_constants(root):
            for cell in root.iter(NS + 'c'):
                formula = cell.find(NS + 'f')
                if formula is not None:
                    assert cell.find(NS + 'v') is not None
                    cell.remove(formula)
        check('all_numeric_constants', 1, transform=all_constants)
        check('all_teacher_wrong_denominator', 0, {'P5': ('formula', 'M5/(D5+I5)*100')})
        check('wrong_headcount_denominator', 0, {'H5': ('formula', 'F5/N5')})
        check('wrong_qualification_population', 0, {'D5': ('number', 466372.34)})
        check('rounded_components_as_total', 0, {'D13': ('formula', 'E13+F13')})
        check('text_number', 0, {'D5': ('text', '451719.5')})
        check('boolean_number', 0, {'G5': ('bool', True)})
        check('missing_observation', 0, {'D5': ('blank', None)})
        check('extra_right_column', 0, {'Q5': ('number', 1)})
        check('extra_title', 0, {'A25': ('text', 'Extra report')})
        check('wrong_parent', 0, {'A6': ('text', 'Secondary')})
        check('wrong_header_path', 0, {'D2': ('text', 'Without QTS')})
        check('invalid_python_underscore', 0, {'D5': ('formula', '451_719.5')})
        check('invalid_python_comment', 0, {'D5': ('formula', '451719.5 # comment')})
        check('invalid_function_trailing_argument', 0, {'D5': ('formula', 'SUM(451719.5,)')})
        check('circular_reference', 0, {'D5': ('formula', 'D5')})
        check('cross_sheet_reference', 0, {'D5': ('formula', "'Other'!D5")})
        check('unquoted_spaced_sheet_reference', 0, {'P5': ('formula', 'Teacher capacity!M5/D5*100')})
        def stale_cache(root):
            node = next(c for c in root.iter(NS + 'c') if c.get('r') == 'P5')
            node.find(NS + 'f').text = '1+1'
        check('incorrect_formula_with_correct_stale_cache', 0, transform=stale_cache)
        def missing_merge(root):
            parent = root.find(NS + 'mergeCells')
            parent.remove(parent[0])
        check('missing_semantic_merge', 0, transform=missing_merge)
        def identity_merge(root):
            parent = root.find(NS + 'mergeCells')
            ET.SubElement(parent, NS + 'mergeCell', {'ref': 'D5:D5'})
            parent.set('count', str(len(parent)))
        check('identity_merge_ignored', 1, transform=identity_merge)
        def hidden_row(root):
            row = next(r for r in root.iter(NS + 'row') if r.get('r') == '5')
            row.set('hidden', '1')
        check('hidden_data_row', 0, transform=hidden_row)
        def hidden_columns(root):
            columns = root.find(NS + 'cols')
            if columns is None:
                columns = ET.Element(NS + 'cols')
                root.insert(0, columns)
            ET.SubElement(columns, NS + 'col', {'min': '4', 'max': '6', 'hidden': '1'})
        check('hidden_grouped_columns', 0, transform=hidden_columns)
        def style_extent(root):
            data = root.find(NS + 'sheetData')
            row = ET.SubElement(data, NS + 'row', {'r': '1048576'})
            ET.SubElement(row, NS + 'c', {'r': 'XFD1048576', 's': '0'})
            dimension = root.find(NS + 'dimension')
            if dimension is None:
                dimension = ET.Element(NS + 'dimension')
                root.insert(0, dimension)
            dimension.set('ref', 'A1:XFD1048576')
        check('style_only_extents', 1, transform=style_extent)
        def translate(root):
            from openpyxl.formula.translate import Translator
            for row in root.iter(NS + 'row'):
                row.set('r', str(int(row.get('r')) + 2))
            for cell in root.iter(NS + 'c'):
                old = cell.get('r')
                r, c = address_parts(old)
                new = as_address(r + 2, c + 2)
                cell.set('r', new)
                formula = cell.find(NS + 'f')
                if formula is not None:
                    formula.text = Translator('=' + formula.text, origin=old).translate_formula(new)[1:]
            for merge in root.iter(NS + 'mergeCell'):
                bounds = [address_parts(a) for a in merge.get('ref').split(':')]
                merge.set('ref', ':'.join(as_address(r + 2, c + 2) for r, c in bounds))
            dimension = root.find(NS + 'dimension')
            if dimension is None:
                dimension = ET.Element(NS + 'dimension')
                root.insert(0, dimension)
            dimension.set('ref', 'C3:R26')
        check('whole_block_translation_with_formulas', 1, transform=translate)
        rewrite_workbook(HERE / 'input.xlsx', target, {'D8': ('number', 999999)})
        try:
            evaluator.read_input(target)
            raise AssertionError('Modified input was accepted')
        except ValueError as error:
            assert 'SHA-256' in str(error)
        checks.append('input_hash_tampering')
        assert evaluator.evaluate(HERE / 'input.xlsx')['hard_task_success'] == 0
        checks.append('source_input_is_not_an_answer')
        rels_ns = '{http://schemas.openxmlformats.org/package/2006/relationships}'
        docrel_ns = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
        with ZipFile(source) as archive, ZipFile(target, 'w') as out:
            for info in archive.infolist():
                data = archive.read(info.filename)
                if info.filename == 'xl/workbook.xml':
                    root = ET.fromstring(data)
                    ET.SubElement(root.find(NS + 'sheets'), NS + 'sheet', {
                        'name': 'Hidden blank', 'sheetId': '2', 'state': 'hidden', docrel_ns + 'id': 'rIdHiddenBlank'})
                    data = ET.tostring(root, encoding='utf-8')
                elif info.filename == 'xl/_rels/workbook.xml.rels':
                    root = ET.fromstring(data)
                    ET.SubElement(root, rels_ns + 'Relationship', {'Id': 'rIdHiddenBlank',
                        'Type': docrel_ns[1:-1] + '/worksheet', 'Target': 'worksheets/hidden_blank.xml'})
                    data = ET.tostring(root, encoding='utf-8')
                out.writestr(info, data)
            out.writestr('xl/worksheets/hidden_blank.xml',
                         '<worksheet xmlns="' + NS[1:-1] + '"><sheetData/></worksheet>')
        result = evaluator.evaluate(target)
        assert result['hard_task_success'] == 0 and 'Exactly one' in result['errors'][0], result
        checks.append('hidden_blank_worksheet')
    return checks


def main():
    parser = argparse.ArgumentParser(description='Independent official-source reconciliation and case checks')
    parser.add_argument('--official-csv', type=Path, help='Optional exact downloaded DfE CSV for complete source reconciliation')
    parser.add_argument('--check-evaluator', action='store_true')
    args = parser.parse_args()
    meta, result = validate_reference()
    if args.official_csv:
        result['official_csv_observations_verified'] = verify_official_csv(args.official_csv, meta)
    if args.check_evaluator:
        result['evaluator_checks'] = evaluator_checks()
        result['evaluator_checks_passed'] = len(result['evaluator_checks'])
    result['status'] = 'PASS'
    print(json.dumps(result, ensure_ascii=False, indent=2))


if __name__ == '__main__':
    main()
