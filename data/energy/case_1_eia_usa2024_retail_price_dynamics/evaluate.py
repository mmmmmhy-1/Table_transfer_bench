#!/usr/bin/env python3
"""Independent, deterministic evaluator for EIA USA 2024 Case 1.

USAGE: python evaluate.py path/to/submission.xlsx
- Reads only this case's published `input.xlsx` (never gold_output.xlsx).
- Accepts equivalent numeric values or supported same-sheet arithmetic formulas.
- Validates semantic 2-tier headers and actual merges, source coverage, numeric
  precision, percentage types/formats, source attribution and year order.
- Formula expression and cache, if present, must agree. No arbitrary code runs.
"""
from __future__ import annotations

import ast
import json
import math
import re
import sys
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path

BASE = Path(__file__).resolve().parent
SECTORS = ('Residential', 'Commercial', 'Industrial', 'Other', 'Transportation', 'Total')
CATEGORIES = list(SECTORS) * 2 + list(SECTORS[:-1])
HEADERS = ('Average Price (cents/kWh)', 'YoY Change (%)', 'Premium vs US (%)')
XNS = {'x': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
PKG = '{http://schemas.openxmlformats.org/package/2006/relationships}'
OFFICE = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'


def col_letters(n):
    s = ''
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def read_xlsx(path):
    with zipfile.ZipFile(path) as z:
        strings = []
        if 'xl/sharedStrings.xml' in z.namelist():
            root = ET.fromstring(z.read('xl/sharedStrings.xml'))
            strings = [''.join(t.itertext()) for t in root.findall('x:si', XNS)]
        book = ET.fromstring(z.read('xl/workbook.xml'))
        sheets = book.findall('.//x:sheets/x:sheet', XNS)
        rel_root = ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))
        rels = {el.get('Id'): el.get('Target') for el in rel_root}
        outputs = []
        for sh in sheets:
            tgt = rels[sh.get(OFFICE + 'id')]
            name = tgt.lstrip('/') if tgt.startswith('/') else 'xl/' + tgt
            name = name.replace('xl/xl/', 'xl/')
            xml = ET.fromstring(z.read(name))
            cells = {}
            for cell in xml.findall('.//x:sheetData/x:row/x:c', XNS):
                v = cell.find('x:v', XNS)
                f = cell.find('x:f', XNS)
                inline = cell.find('x:is', XNS)
                raw = v.text if v is not None else (''.join(inline.itertext()) if inline is not None else None)
                if raw is not None:
                    typ = cell.get('t')
                    if typ == 's':
                        raw = strings[int(raw)]
                    elif typ not in ('e', 'str', 'inlineStr', 'b'):
                        try:
                            raw = float(raw)
                            if raw.is_integer(): raw = int(raw)
                        except (ValueError, TypeError):
                            pass
                cells[cell.get('r')] = {'v': raw, 'f': f.text if f is not None else None, 'style': int(cell.get('s', 0))}
            merges = {m.get('ref') for m in xml.findall('.//x:mergeCell', XNS)}
            outputs.append({'name': sh.get('name'), 'cells': cells, 'merges': merges})
        st = ET.fromstring(z.read('xl/styles.xml')) if 'xl/styles.xml' in z.namelist() else None
        formats = {}
        xf = []
        if st is not None:
            fmts = st.find('x:numFmts', XNS)
            if fmts is not None:
                formats = {int(x.get('numFmtId')): x.get('formatCode', '') for x in fmts}
            allxf = st.find('x:cellXfs', XNS)
            if allxf is not None:
                xf = [int(x.get('numFmtId', '0')) for x in allxf]
        return outputs, formats, xf


def val(sh, ref):
    c = sh['cells'].get(ref)
    return c.get('v') if c else None


def norm(s):
    return re.sub(r'\s+', ' ', str(s or '').strip()).casefold()


def load_source(path):
    sheets, _, _ = read_xlsx(path)
    if len(sheets) != 1:
        raise ValueError('Input must be a one-sheet Table 8 workbook')
    sh = sheets[0]
    if not norm(val(sh, 'A1')).startswith('table 8.'):
        raise ValueError('Input is not the authentic EIA Table 8 adaptation')
    hr = next((r for r in range(1, 20) if norm(val(sh, f'A{r}')) == 'sector'), None)
    if hr is None:
        raise ValueError('Source year header not found')
    years = {}
    for j in range(2, 60):
        raw = val(sh, f'{col_letters(j)}{hr}')
        m = re.search(r'year\s*(\d{4})', str(raw or ''), re.I)
        if m:
            y = int(m.group(1))
            if y in years:
                raise ValueError(f'Duplicate source year {y}')
            years[y] = col_letters(j)
    if sorted(years) != list(range(1990, 2025)):
        raise ValueError('Input year span incomplete')
    start = {}
    for r in range(hr + 1, 45):
        label = norm(val(sh, f'A{r}'))
        if label.startswith('sales (megawatt'):
            start['Sales'] = r
        elif label.startswith('revenue (thousand'):
            start['Revenue'] = r
        elif label == 'customers':
            start['Customers'] = r
    if set(start) != {'Sales', 'Revenue', 'Customers'}:
        raise ValueError('Required source blocks missing')
    source = {}
    for metric in start:
        source[metric] = {}
        for i, sector in enumerate(SECTORS, 1):
            r = start[metric] + i
            if norm(val(sh, f'A{r}')) != sector.casefold():
                raise ValueError(f'Source row mismatch: {metric}/{sector}')
            for y, letter in years.items():
                v = val(sh, f'{letter}{r}')
                if v == 'NA': v = None
                elif not isinstance(v, (int, float)) or v < 0:
                    raise ValueError(f'Bad source numeric value {metric}/{sector}/{y}: {v}')
                source[metric][(y, sector)] = v
    return source


def formula_value(sh, ref, visited=None):
    if visited is None: visited = set()
    if ref in visited:
        raise ValueError(f'Circular formula at {ref}')
    cell = sh['cells'].get(ref)
    if cell is None: return None
    f = cell['f']
    if f is None:
        return cell['v']
    f = f.lstrip('=').replace('$', '').replace('^', '**')
    # Only explicit references to this worksheet are permitted.
    for name in ("'Price Dynamics'!", 'Price Dynamics!'):
        f = f.replace(name, '')
    tree = ast.parse(f, mode='eval')
    visited = visited | {ref}

    def ev(node):
        if isinstance(node, ast.Expression): return ev(node.body)
        if isinstance(node, ast.Constant) and isinstance(node.value, (float, int)) and not isinstance(node.value, bool):
            return node.value
        if isinstance(node, ast.UnaryOp):
            v = ev(node.operand)
            if isinstance(node.op, ast.UAdd): return v
            if isinstance(node.op, ast.USub): return -v
        if isinstance(node, ast.BinOp):
            a, b = ev(node.left), ev(node.right)
            if not isinstance(a, (int, float)) or not isinstance(b, (int, float)):
                raise ValueError('Arithmetic formula references nonnumeric cell')
            if isinstance(node.op, ast.Add): return a + b
            if isinstance(node.op, ast.Sub): return a - b
            if isinstance(node.op, ast.Mult): return a * b
            if isinstance(node.op, ast.Div): return a / b
            if isinstance(node.op, ast.Pow): return a ** b
        if isinstance(node, ast.Name) and re.fullmatch(r'[A-Z]{1,3}[1-9][0-9]*', node.id.upper()):
            return formula_value(sh, node.id.upper(), visited)
        raise ValueError(f'Unsupported/untrusted formula construct: {type(node).__name__}')

    result = ev(tree)
    if not isinstance(result, (int, float)) or not math.isfinite(result):
        raise ValueError(f'Bad computed formula at {ref}')
    if isinstance(cell['v'], (int, float)) and not math.isclose(result, cell['v'], rel_tol=1e-9, abs_tol=1e-8):
        raise ValueError(f'Stale/inconsistent cached formula at {ref}: formula={result}, cache={cell["v"]}')
    return result


def format_for_cell(sh, ref, formats, xfs):
    cell = sh['cells'].get(ref)
    if cell is None: return ''
    ix = cell['style']
    nfid = xfs[ix] if 0 <= ix < len(xfs) else 0
    builtin = {2: '0.00', 10: '0.00%', 9: '0%'}
    return formats.get(nfid, builtin.get(nfid, ''))


def validate(submission):
    errors = []
    input_data = load_source(BASE / 'input.xlsx')
    sheets, formats, xfs = read_xlsx(Path(submission))
    if len(sheets) != 1 or sheets[0]['name'] != 'Price Dynamics':
        return {'passed': False, 'errors': ['Exactly one worksheet named Price Dynamics is required']}
    sh = sheets[0]
    header = next((r for r in range(1, 26) if norm(val(sh, f'A{r}')) == 'year' and norm(val(sh, f'B{r+1}')) == 'residential'), None)
    if header is None:
        return {'passed': False, 'errors': ['Cannot find 2-level grouped header with Year in the first column']}
    ranges = [f'A{header}:A{header+1}', f'B{header}:G{header}', f'H{header}:M{header}', f'N{header}:R{header}']
    for rg in ranges:
        if rg not in sh['merges']:
            errors.append(f'Missing semantic header merge {rg}')
    for ref, expected in ((f'B{header}', HEADERS[0]), (f'H{header}', HEADERS[1]), (f'N{header}', HEADERS[2])):
        if norm(val(sh, ref)) != norm(expected):
            errors.append(f'Group header at {ref}: expected {expected!r}, got {val(sh, ref)!r}')
    for j, cat in enumerate(CATEGORIES, 2):
        ref = f'{col_letters(j)}{header+1}'
        if norm(val(sh, ref)) != norm(cat):
            errors.append(f'Industry header {ref} should be {cat}')
    count = {'price': 0, 'yoy': 0, 'premium': 0, 'missing': 0}
    for y in range(1990, 2025):
        r = header + 2 + y - 1990
        actual_year = val(sh, f'A{r}')
        if actual_year != y or isinstance(actual_year, bool):
            errors.append(f'A{r} should contain numeric year {y}, got {actual_year!r}')
        prices = {}
        for s in SECTORS:
            sales = input_data['Sales'][(y, s)]
            revenue = input_data['Revenue'][(y, s)]
            prices[s] = revenue / sales * 100 if isinstance(sales, (int, float)) and sales > 0 else None
        for j, s in enumerate(SECTORS, 2):
            actual = prices[s]
            errors.extend(check_numeric(sh, f'{col_letters(j)}{r}', actual, 'price', count, formats, xfs))
        for j, s in enumerate(SECTORS, 8):
            prev = input_data['Sales'].get((y - 1, s))
            if prices[s] is None or not isinstance(prev, (int, float)) or prev <= 0:
                expected = None
            else:
                prev_price = input_data['Revenue'][(y-1, s)] / prev * 100
                expected = prices[s] / prev_price - 1
            errors.extend(check_numeric(sh, f'{col_letters(j)}{r}', expected, 'yoy', count, formats, xfs))
        for j, s in enumerate(SECTORS[:-1], 14):
            expected = (prices[s] / prices['Total'] - 1) if prices[s] is not None else None
            errors.extend(check_numeric(sh, f'{col_letters(j)}{r}', expected, 'premium', count, formats, xfs))
        # No extraneous data fields to the right of the required 18-column table.
        for j in range(19, 28):
            ref = f'{col_letters(j)}{r}'
            if val(sh, ref) is not None or (sh['cells'].get(ref) or {}).get('f') is not None:
                errors.append(f'Unexpected extra data column {ref}')
    after = header + 37
    if isinstance(val(sh, f'A{after}'), (int, float)):
        errors.append('Unexpected extra Year row after 2024')
    # The required source attribution may be in title, subtitle, or footer.
    prose = ' '.join(str(c['v']) for c in sh['cells'].values() if isinstance(c['v'], str))
    if 'EIA' not in prose and 'Energy Information Administration' not in prose and 'eia.gov' not in prose:
        errors.append('The source attribution is missing')
    return {'passed': not errors, 'errors': errors[:50], 'checked_years': 35,
            'checked_derived_cells': sum(count[k] for k in ('price','yoy','premium')),
            'checked_missing_cells': count['missing'], 'numeric_by_metric': count,
            'header_row': header}


def check_numeric(sh, ref, expected, kind, count, formats, xfs):
    errors = []
    raw = sh['cells'].get(ref)
    if expected is None:
        count['missing'] += 1
        if raw is not None and (raw['v'] is not None or raw['f'] is not None):
            errors.append(f'{ref}: unavailable value must be blank, not {raw["v"]!r}')
        return errors
    count[kind] += 1
    try:
        actual = formula_value(sh, ref)
    except Exception as exc:
        return [f'{ref}: invalid formula ({str(exc)[:100]})']
    if not isinstance(actual, (int, float)) or isinstance(actual, bool):
        return [f'{ref}: expected Excel numeric value {expected:.8g}, got {actual!r}']
    if not math.isclose(actual, expected, abs_tol=1e-8, rel_tol=1e-9):
        errors.append(f'{ref}: expected {expected:.9g}, got {actual:.9g}')
    fmt = format_for_cell(sh, ref, formats, xfs)
    if kind == 'price':
        if '%' in fmt or not re.search(r'0\.00', fmt):
            errors.append(f'{ref}: average price must display 2 decimals, not {fmt!r}')
    else:
        if not re.search(r'0\.00\s*%', fmt):
            errors.append(f'{ref}: {kind} must display Excel fraction as 0.00%, not {fmt!r}')
    return errors




def evaluate(candidate):
    """Return the benchmark runner's common score contract."""
    try:
        result = validate(candidate)
    except Exception as exc:
        return {'hard_task_success': 0, 'errors': [str(exc) or type(exc).__name__]}
    return {**result, 'hard_task_success': int(result['passed']),
            'errors': result.get('errors', result.get('issues', []))}

if __name__ == '__main__':
    if len(sys.argv) != 2:
        print('usage: python evaluate.py path/to/submission.xlsx', file=sys.stderr)
        sys.exit(2)
    try:
        result = validate(sys.argv[1])
    except Exception as exc:
        result = {'passed': False, 'errors': [f'Failed to inspect workbook: {type(exc).__name__}: {exc}']}
    print(json.dumps(result, indent=2))
    sys.exit(0 if result['passed'] else 1)
