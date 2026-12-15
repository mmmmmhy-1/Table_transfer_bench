"""Self-contained, bounded evaluator for numeric Excel report formulas.

No Python eval; unsupported Excel syntax fails closed. Copy this source into a
case evaluator rather than adding a shared runtime dependency to a case package.
"""
import math
import re
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP, localcontext
from openpyxl.formula import Tokenizer
from openpyxl.utils.cell import range_boundaries


class FormulaError(ValueError):
    pass


_EXCEL_NUMBER = re.compile(r'(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)(?:[Ee][+-]?[0-9]+)?\Z')
_EXCEL_REFERENCE = re.compile(r'\$?[A-Za-z]{1,3}\$?[1-9][0-9]{0,6}(?::\$?[A-Za-z]{1,3}\$?[1-9][0-9]{0,6})?\Z')


def numeric_value(ws, cell, bounds, cached_ws=None, seen=frozenset(), _state=None):
    """Return a literal or independently calculate a numeric formula.

    bounds=(min_col,min_row,max_col,max_row) is the permitted report rectangle.
    Literal type validation is the case caller's responsibility. Formula cached
    results, when present, must agree with the expression, including type.
    """
    if isinstance(cell, str):
        cell = ws[cell]
    if cell.data_type != 'f':
        if cell.data_type == 'e':
            raise FormulaError('Referenced Excel error at ' + cell.coordinate)
        return cell.value
    key = cell.coordinate
    if key in seen:
        raise FormulaError('Circular or excessively deep formula at ' + key)
    if _state is None:
        _state = {'memo': {}, 'reference_cells': 0, 'formula_cells': 0}
    if key in _state['memo']:
        return _state['memo'][key]
    if len(seen) >= 40:
        raise FormulaError('Circular or excessively deep formula at ' + key)
    _state['formula_cells'] += 1
    if _state['formula_cells'] > 6000:
        raise FormulaError('Formula dependency budget exceeded')
    formula = cell.value
    if not isinstance(formula, str) or not formula.startswith('=') or len(formula) > 1200:
        raise FormulaError('Invalid or oversized formula')
    visited = seen | {key}
    try:
        tokens = [t for t in Tokenizer(formula).items if t.type != 'WHITE-SPACE']
    except Exception as exc:
        raise FormulaError('Invalid Excel formula syntax') from exc
    if not tokens or len(tokens) > 300:
        raise FormulaError('Empty or oversized formula')

    def number(value):
        if value is None:
            return Decimal(0)
        if isinstance(value, bool) or not isinstance(value, (int, float, Decimal)):
            raise FormulaError('Non-numeric formula operand')
        result = Decimal(str(value))
        if not result.is_finite():
            raise FormulaError('Non-finite formula operand')
        return result

    def reference(text):
        if any(x in text for x in ('[', ']', '#')):
            raise FormulaError('External or structured references are not permitted')
        ref = text
        if '!' in text:
            owner, ref = text.rsplit('!', 1)
            if owner.startswith("'"):
                if not owner.endswith("'") or len(owner) < 2:
                    raise FormulaError('Malformed quoted worksheet name')
                interior = owner[1:-1]
                if "'" in interior.replace("''", ''):
                    raise FormulaError('Unescaped worksheet quote')
                owner = interior.replace("''", "'")
            elif not re.fullmatch(r'[^\W\d][\w.]*', owner, re.UNICODE):
                raise FormulaError('Malformed unquoted worksheet name')
            if owner.casefold() != ws.title.casefold():
                raise FormulaError('Only same-worksheet references are supported')
        if not _EXCEL_REFERENCE.fullmatch(ref):
            raise FormulaError('Invalid A1 reference')
        a, b, c, d = range_boundaries(ref.replace('$', '').upper())
        if c is None or d is None:
            c, d = a, b
        x1, y1, x2, y2 = bounds
        if a < x1 or b < y1 or c > x2 or d > y2 or c < a or d < b:
            raise FormulaError('Reference leaves the permitted report')
        size = (c-a+1)*(d-b+1)
        if size > 6000:
            raise FormulaError('Oversized formula reference')
        _state['reference_cells'] += size
        if _state['reference_cells'] > 60000:
            raise FormulaError('Formula reference budget exceeded')
        values = [numeric_value(ws, ws.cell(r, col), bounds, cached_ws, visited, _state)
                  for r in range(b, d+1) for col in range(a, c+1)]
        # Report operands may be numeric, text labels/flags, or blank.  Boolean
        # and date/time cells are not numeric report measurements; do not let an
        # aggregate silently drop them and make a malformed report look valid.
        if any(isinstance(v, bool) or not isinstance(v, (int, float, Decimal, str, type(None)))
               for v in values):
            raise FormulaError('Boolean or date/time formula reference')
        return values if ':' in ref else values[0]

    def flatten(items):
        for item in items:
            if isinstance(item, list):
                yield from flatten(item)
            else:
                yield item

    def function(name, arguments):
        name = name.upper()
        if name not in ('SUM', 'MIN', 'MAX', 'ABS', 'ROUND', 'COUNT', 'AVERAGE'):
            raise FormulaError('Unsupported function: ' + name)
        if name in ('SUM', 'MIN', 'MAX', 'COUNT', 'AVERAGE'):
            if not arguments:
                raise FormulaError('Missing function arguments')
            # Excel aggregate functions ignore text/blank values in references.
            nums = [number(v) for v in flatten(arguments)
                    if isinstance(v, (int, float, Decimal)) and not isinstance(v, bool)]
            if name == 'COUNT':
                return Decimal(len(nums))
            if name == 'SUM':
                return sum(nums, Decimal(0))
            if name == 'MIN':
                return min(nums) if nums else Decimal(0)
            if name == 'MAX':
                return max(nums) if nums else Decimal(0)
            if not nums:
                raise FormulaError('AVERAGE has no numeric values')
            return sum(nums, Decimal(0))/len(nums)
        if any(isinstance(v, list) for v in arguments):
            raise FormulaError('Scalar function received a range')
        if name == 'ABS' and len(arguments) == 1:
            return abs(number(arguments[0]))
        if name == 'ROUND' and len(arguments) == 2:
            places = number(arguments[1])
            if places != places.to_integral_value() or abs(places) > 15:
                raise FormulaError('Invalid rounding precision')
            return number(arguments[0]).quantize(Decimal(1).scaleb(-int(places)), rounding=ROUND_HALF_UP)
        raise FormulaError('Invalid function argument count')

    class Parser:
        def __init__(self):
            self.index = 0
            self.depth = 0

        def peek(self):
            return tokens[self.index] if self.index < len(tokens) else None

        def pop(self):
            token = self.peek()
            if token is None:
                raise FormulaError('Unexpected end of formula')
            self.index += 1
            return token

        def expr(self, minimum=0):
            self.depth += 1
            if self.depth > 60:
                raise FormulaError('Excessive expression nesting')
            try:
                token = self.pop()
                if token.type == 'OPERATOR-PREFIX' and token.value in ('+', '-'):
                    left = number(self.expr(3))
                    if token.value == '-':
                        left = -left
                elif token.type == 'PAREN' and token.subtype == 'OPEN':
                    left = self.expr()
                    close = self.pop()
                    if close.type != 'PAREN' or close.subtype != 'CLOSE':
                        raise FormulaError('Unbalanced parentheses')
                elif token.type == 'FUNC' and token.subtype == 'OPEN':
                    args = []
                    current = self.peek()
                    if current is not None and current.type == 'FUNC' and current.subtype == 'CLOSE':
                        self.pop()
                    else:
                        while True:
                            args.append(self.expr())
                            delim = self.pop()
                            if delim.type == 'FUNC' and delim.subtype == 'CLOSE':
                                break
                            if delim.type != 'SEP' or delim.subtype != 'ARG':
                                raise FormulaError('Invalid function separator')
                            next_token = self.peek()
                            if next_token is None or (next_token.type == 'FUNC' and next_token.subtype == 'CLOSE'):
                                raise FormulaError('Empty trailing function argument')
                    left = function(token.value[:-1], args)
                elif token.type == 'OPERAND' and token.subtype == 'NUMBER':
                    if not _EXCEL_NUMBER.fullmatch(token.value):
                        raise FormulaError('Invalid Excel numeric literal')
                    left = number(Decimal(token.value))
                elif token.type == 'OPERAND' and token.subtype == 'RANGE':
                    left = reference(token.value)
                else:
                    raise FormulaError('Unsupported expression token')
                precedence = {'+': 1, '-': 1, '*': 2, '/': 2}
                while self.peek() is not None:
                    current = self.peek()
                    if current.type == 'OPERATOR-POSTFIX' and current.value == '%':
                        self.pop()
                        left = number(left)/100
                        continue
                    if current.type != 'OPERATOR-INFIX' or current.value not in precedence:
                        break
                    level = precedence[current.value]
                    if level < minimum:
                        break
                    self.pop()
                    right = number(self.expr(level+1))
                    left = number(left)
                    if current.value == '+':
                        left += right
                    elif current.value == '-':
                        left -= right
                    elif current.value == '*':
                        left *= right
                    else:
                        left /= right
                return left
            finally:
                self.depth -= 1

    try:
        with localcontext() as ctx:
            ctx.prec = 40
            parser = Parser()
            calculated = number(parser.expr())
            if parser.peek() is not None:
                raise FormulaError('Unexpected trailing formula token')
    except (ArithmeticError, InvalidOperation, RecursionError) as exc:
        raise FormulaError('Invalid numeric formula calculation') from exc
    if cached_ws is not None:
        cached = cached_ws[key].value
        if cached is not None:
            numeric_cached = number(cached)
            if not math.isclose(float(numeric_cached), float(calculated), rel_tol=1e-10, abs_tol=1e-10):
                raise FormulaError('Formula and cached value disagree at ' + key)
    value = float(calculated)
    if not math.isfinite(value):
        raise FormulaError('Non-finite result')
    _state['memo'][key] = value
    return value


"""BERD reconstruction checker; expected facts come only from pinned input."""
import argparse
import hashlib
import json
from pathlib import Path
from numbers import Real
from decimal import Decimal

import openpyxl
from openpyxl.utils import column_index_from_string

BASE = Path(__file__).resolve().parent
SEMANTIC_ACCOUNTS = [
    ('Company', 'All', 'All'), ('Company', 'Others', 'All'), ('Company', 'Company', 'All'),
    ('Others', 'All', 'All'), ('Others', 'Others', 'All'), ('Others', 'Company', 'All'),
    ('Others', 'Company', 'U.S. government'), ('Others', 'Company', 'Non-U.S. government sources'),
]
HEADERS = {
    (0, 0): 'Industry and company size', (0, 1): 'NAICS code',
    (0, 2): 'Paid for by the company', (0, 8): 'Paid for by others',
    (1, 8): 'Total', (1, 10): 'R&D performed by others (subcontracted or passed-through R&D costs)',
    (1, 12): 'R&D performed by the company', (2, 2): 'Total',
    (2, 4): 'R&D performed by others (purchased and collaborative R&D)',
    (2, 6): 'R&D performed by the company', (2, 12): 'Total',
    (2, 14): 'Paid for by the U.S. government', (2, 16): 'Paid for by non-U.S. government sources',
}
REQUIRED_MERGES = {(1, 1, 1, 3), (2, 1, 2, 3), (3, 1, 8, 2), (9, 1, 18, 1),
                   (9, 2, 10, 3), (11, 2, 12, 3), (13, 2, 18, 2),
                   (3, 3, 4, 3), (5, 3, 6, 3), (7, 3, 8, 3),
                   (13, 3, 14, 3), (15, 3, 16, 3), (17, 3, 18, 3)}


def fail(condition, message):
    if not condition:
        raise ValueError(message)


def is_numeric(value):
    return isinstance(value, (Real, Decimal)) and not isinstance(value, bool) and math.isfinite(float(value))


def integer_display_ok(number_format, value):
    """Check the selected section of an ordinary whole-number Excel format.

    Color and accounting padding are cosmetic. Percent/scaling/date/scientific
    formats change the reported magnitude or precision. Empty/placeholder-only
    zero sections hide a genuine zero. Conditional formats are outside the
    explicitly requested General/ordinary integer-format contract.
    """
    fmt = number_format or 'General'
    sections, current, quoted, escaped = [], '', False, False
    for char in fmt:
        if escaped:
            current += '\\' + char
            escaped = False
        elif char == '\\':
            escaped = True
        elif char == '"':
            quoted = not quoted
            current += char
        elif char == ';' and not quoted:
            sections.append(current)
            current = ''
        else:
            current += char
    if quoted or escaped:
        return False
    sections.append(current)
    if len(sections) > 4:
        return False
    selected = sections[2] if value == 0 and len(sections) >= 3 else sections[1] if value < 0 and len(sections) >= 2 else sections[0]
    # Remove standard color directives; conditions and other bracketed semantic
    # directives are deliberately not mistaken for harmless styling.
    selected = re.sub(r'\[(?:Black|Blue|Cyan|Green|Magenta|Red|White|Yellow|Color\s*[0-9]+)\]', '', selected, flags=re.I)
    if '[' in selected or ']' in selected or '%' in selected or '\u2030' in selected:
        return False
    selected = re.sub(r'[_*].', '', selected)
    # Currency symbols and padding do not rescale a number. Arbitrary literal
    # words or digits can hide/substitute a displayed value and are rejected.
    for literal in re.findall(r'"([^"]*)"', selected):
        if literal.strip() not in ('', '$', 'US$', 'USD'):
            return False
    selected = re.sub(r'"[^"]*"', '', selected)
    selected = re.sub(r'\\([ ()+\-$])', r'\1', selected).strip()
    if selected.lower() == 'general':
        return True
    if not re.fullmatch(r'[ #0?,()+\-$]+', selected) or '0' not in selected:
        return False
    last_digit = max(selected.rfind('0'), selected.rfind('#'), selected.rfind('?'))
    return ',' not in selected[last_digit + 1:]


def text_equivalent(value, expected):
    return isinstance(value, str) and ' '.join(value.split()) == ' '.join(expected.split())


def pinned_expected():
    metadata = json.loads((BASE / 'metadata.json').read_text(encoding='utf-8'))
    actual_hash = hashlib.sha256((BASE / 'input.xlsx').read_bytes()).hexdigest()
    fail(actual_hash == metadata['integration']['artifact_sha256']['input.xlsx'], 'Pinned input SHA-256 mismatch')
    book = openpyxl.load_workbook(BASE / 'input.xlsx', data_only=False)
    fail(book.sheetnames == ['Amounts', 'Reference'], 'Invalid input worksheet set')
    matrix, ref = book['Amounts'], book['Reference']

    # Read the independent directory until its first empty key, never pairing
    # these rows with the matrix's physical row positions.
    directory = {}
    for row in range(5, ref.max_row + 1):
        key = ref.cell(row, 1).value
        if key is None:
            break
        fail(isinstance(key, str) and key not in directory, 'Duplicate/invalid directory key')
        parent, order, label, naics = [ref.cell(row, col).value for col in range(2, 6)]
        fail(parent is None or isinstance(parent, str), 'Invalid directory parent')
        fail(isinstance(order, int) and not isinstance(order, bool) and order > 0, 'Invalid sibling order')
        fail(isinstance(label, str) and isinstance(naics, str), 'Directory labels must be text')
        directory[key] = dict(parent=parent, order=order, label=label, naics=naics)

    by_semantics = {}
    accounts = {}
    for row in range(5, 13):
        code = ref.cell(row, 7).value
        semantic = tuple(ref.cell(row, col).value for col in range(8, 11))
        fail(code not in accounts and semantic not in by_semantics and semantic in SEMANTIC_ACCOUNTS,
             'Ambiguous or invalid account register')
        accounts[code] = semantic
        by_semantics[semantic] = code
    fail(set(by_semantics) == set(SEMANTIC_ACCOUNTS), 'Incomplete account meaning coverage')
    output_accounts = [by_semantics[s] for s in SEMANTIC_ACCOUNTS]
    columns = [matrix.cell(5, col).value for col in range(2, 10)]
    fail(len(set(columns)) == len(columns) and set(columns) == set(accounts), 'Invalid amount account columns')

    amounts = {}
    for row in range(6, matrix.max_row + 1):
        key = matrix.cell(row, 1).value
        if key is None:
            break
        fail(key in directory and key not in amounts, 'Unknown or duplicate amount industry key')
        data = {}
        for col, account in enumerate(columns, 2):
            raw = matrix.cell(row, col).value
            fail(is_numeric(raw) or raw in ('D', '*'), 'Invalid input monetary value or marker')
            data[account] = float(Decimal(str(raw)) / 1000) if is_numeric(raw) else raw
        amounts[key] = data
    fail(set(amounts) == set(directory), 'Directory and amount key coverage mismatch')

    qualities = {}
    for row in range(15, ref.max_row + 1):
        key = ref.cell(row, 7).value
        if key is None:
            break
        account, mark = ref.cell(row, 8).value, ref.cell(row, 9).value
        pair = (key, account)
        fail(key in directory and account in accounts and pair not in qualities and mark in ('i', 'r'),
             'Invalid/duplicate qualifier key')
        qualities[pair] = mark

    children = {}
    for key, record in directory.items():
        parent = record['parent']
        fail(parent is None or parent in directory, 'Missing directory parent')
        children.setdefault(parent, []).append(key)
    fail(len(children.get(None, [])) == 1, 'Directory must have exactly one root')
    for parent, keys in children.items():
        orders = [directory[k]['order'] for k in keys]
        fail(len(set(orders)) == len(orders), 'Duplicate sibling order')
        keys.sort(key=lambda k: directory[k]['order'])
    records, visited = [], set()

    def visit(key, depth):
        fail(key not in visited, 'Cycle in industry directory')
        visited.add(key)
        industry = directory[key]
        values = [industry['label'], industry['naics']]
        for account in output_accounts:
            values.extend([amounts[key][account], qualities.get((key, account))])
        records.append({'key': key, 'depth': depth, 'values': values})
        for child in children.get(key, []):
            visit(child, depth + 1)
    visit(children[None][0], 0)
    fail(visited == set(directory), 'Disconnected directory members')
    return records


def evaluate(path):
    checks, errors = {}, []
    try:
        expected = pinned_expected()
        book = openpyxl.load_workbook(path, data_only=False)
        cached = openpyxl.load_workbook(path, data_only=True)
        fail(book.sheetnames == ['Domestic R&D'], 'Exactly one worksheet named Domestic R&D is required')
        ws, cache = book.active, cached.active
        fail(ws.sheet_state == 'visible', 'The report worksheet must be visible')
        occupied = [c for c in ws._cells.values() if c.value is not None]
        anchors = [c for c in occupied if text_equivalent(c.value, HEADERS[(0, 0)])]
        fail(len(anchors) == 1, 'The report must have one unambiguous industry header')
        anchor = anchors[0]
        ar, ac = anchor.row, anchor.column
        end_r, end_c = ar + 2 + len(expected), ac + 17
        bounds = (ac, ar, end_c, end_r)
        fail(all(ar <= c.row <= end_r and ac <= c.column <= end_c for c in occupied),
             'Unexpected nonempty content outside the report')
        fail(not any(dim.hidden and ar <= row <= end_r for row, dim in ws.row_dimensions.items()),
             'Report rows cannot be hidden')
        for name, dim in ws.column_dimensions.items():
            first = dim.min or column_index_from_string(name)
            last = dim.max or first
            fail(not (dim.hidden and first <= end_c and last >= ac), 'Report columns cannot be hidden')
        # Color-only conditional styling is cosmetic. A differential number
        # format could otherwise turn a verified million-dollar value into a
        # percentage or a hidden/scaled display after this cell-level check.
        for conditional, rules in ws.conditional_formatting._cf_rules.items():
            touches_report = any(r.min_col <= end_c and r.max_col >= ac and r.min_row <= end_r and r.max_row >= ar
                                 for r in conditional.sqref.ranges)
            if touches_report:
                fail(not any(rule.dxf is not None and rule.dxf.numFmt is not None for rule in rules),
                     'Conditional number formats are outside the ordinary integer-format contract')

        for rr in range(3):
            for cc in range(18):
                cell = ws.cell(ar + rr, ac + cc)
                want = HEADERS.get((rr, cc))
                correct = cell.value is None if want is None else text_equivalent(cell.value, want)
                if not correct:
                    errors.append('Header mismatch at ' + cell.coordinate)
        actual_merges = {(m.min_col - ac + 1, m.min_row - ar + 1, m.max_col - ac + 1, m.max_row - ar + 1)
                         for m in ws.merged_cells.ranges if (m.min_col, m.min_row) != (m.max_col, m.max_row)}
        if actual_merges != REQUIRED_MERGES:
            errors.append('Semantic header merges do not match the required unequal-depth tree')
        checks['header_merge_count'] = len(actual_merges)

        numeric_count = marker_count = flag_count = blank_count = 0
        for index, record in enumerate(expected):
            row = ar + 3 + index
            for cc, want in enumerate(record['values']):
                cell = ws.cell(row, ac + cc)
                value = cell.value
                if cc == 0:
                    leading = len(value) - len(value.lstrip(' ')) if isinstance(value, str) else -1
                    depth = leading / 2 + (cell.alignment.indent or 0)
                    if not text_equivalent(value, want) or depth != record['depth']:
                        errors.append('Industry identity/order/depth mismatch at ' + cell.coordinate)
                elif cc == 1:
                    if not text_equivalent(value, want):
                        errors.append('NAICS label mismatch at ' + cell.coordinate)
                elif want is None:
                    blank_count += 1
                    if value is not None:
                        errors.append('Expected an empty quality cell at ' + cell.coordinate)
                elif isinstance(want, str):
                    marker_count += int(want in ('D', '*'))
                    flag_count += int(want in ('i', 'r'))
                    if value != want or cell.data_type == 'f':
                        errors.append('Publication marker/qualifier mismatch at ' + cell.coordinate)
                else:
                    numeric_count += 1
                    try:
                        calculated = numeric_value(ws, cell, bounds, cache)
                        if not is_numeric(calculated) or not math.isclose(float(calculated), want, rel_tol=0, abs_tol=1e-8):
                            errors.append('Numeric estimate mismatch at ' + cell.coordinate)
                        elif not integer_display_ok(cell.number_format, float(calculated)):
                            errors.append('Estimate must display whole millions without scaling or concealment at ' + cell.coordinate)
                    except (ValueError, TypeError, ArithmeticError) as exc:
                        errors.append('Invalid numeric formula at ' + cell.coordinate + ': ' + str(exc))
        checks.update(data_rows=len(expected), numeric_estimates=numeric_count,
                      estimate_markers=marker_count, quality_flags=flag_count, empty_quality_cells=blank_count,
                      report_anchor=anchor.coordinate, input_integrity='SHA-256 verified')
        return {'hard_task_success': int(not errors), 'errors': errors[:25],
                'error_count': len(errors), 'checks': checks}
    except Exception as exc:
        return {'hard_task_success': 0, 'errors': [str(exc)], 'error_count': 1, 'checks': checks}


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('submission', type=Path)
    args = parser.parse_args()
    result = evaluate(args.submission)
    print(json.dumps(result, ensure_ascii=False, indent=2))
    raise SystemExit(0 if result['hard_task_success'] else 1)
