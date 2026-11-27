#!/usr/bin/env python3
"""Self-contained positive and adversarial tests; Python stdlib only.

No editing packages are needed: individual OOXML cells, styles, and formulas
are mutated in an isolated temporary workbook and then checked by evaluate.py.
"""
from __future__ import annotations

import copy
import hashlib
import re
import tempfile
import zipfile
from pathlib import Path
import xml.etree.ElementTree as ET

from evaluate import BASE, PART_SECTORS, load_source, validate
from build_gold import make_package, make_workbook

GOLD = BASE / 'gold_output.xlsx'
NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
SHEET_FILE = 'xl/worksheets/sheet1.xml'
STYLES_FILE = 'xl/styles.xml'
ET.register_namespace('', NS)


def q(t):
    return '{' + NS + '}' + t


class Mutator:
    def __init__(self):
        with zipfile.ZipFile(GOLD) as z:
            self.files = {name: z.read(name) for name in z.namelist()}
        self.sheet = ET.fromstring(self.files[SHEET_FILE])
        self.styles = ET.fromstring(self.files[STYLES_FILE])

    def cell(self, ref):
        for c in self.sheet.findall('.//' + q('sheetData') + '/' + q('row') + '/' + q('c')):
            if c.get('r') == ref:
                return c
        rownum = int(re.search(r'\d+$', ref).group())
        sheetdata = self.sheet.find(q('sheetData'))
        row = next((r for r in sheetdata if int(r.get('r')) == rownum), None)
        if row is None:
            row = ET.Element(q('row'), {'r': str(rownum)})
            for i, existing in enumerate(sheetdata):
                if int(existing.get('r')) > rownum:
                    sheetdata.insert(i, row)
                    break
            else:
                sheetdata.append(row)
        cell = ET.Element(q('c'), {'r': ref})
        row.append(cell)
        return cell

    def _reset(self, ref):
        cell = self.cell(ref)
        for child in list(cell):
            cell.remove(child)
        cell.attrib.pop('t', None)
        return cell

    def number(self, ref, number):
        cell = self._reset(ref)
        ET.SubElement(cell, q('v')).text = str(number)

    def text(self, ref, value):
        cell = self._reset(ref)
        cell.set('t', 'inlineStr')
        ET.SubElement(ET.SubElement(cell, q('is')), q('t')).text = value

    def formula(self, ref, expression):
        cell = self._reset(ref)
        ET.SubElement(cell, q('f')).text = expression.lstrip('=')
        # No cache intentionally: eval must calculate safe formulas itself.

    def numformat(self, ref, fmt):
        cell = self.cell(ref)
        oldidx = int(cell.get('s', '0'))
        formats = self.styles.find(q('numFmts'))
        if formats is None:
            formats = ET.Element(q('numFmts'))
            self.styles.insert(0, formats)
        next_id = max([163] + [int(n.get('numFmtId')) for n in formats]) + 1
        ET.SubElement(formats, q('numFmt'), {'numFmtId': str(next_id), 'formatCode': fmt})
        formats.set('count', str(len(formats)))
        xfs = self.styles.find(q('cellXfs'))
        xf = copy.deepcopy(xfs[oldidx])
        xf.set('numFmtId', str(next_id))
        xf.set('applyNumberFormat', '1')
        xfs.append(xf)
        xfs.set('count', str(len(xfs)))
        cell.set('s', str(len(xfs) - 1))

    def shift_rows(self, delta):
        # Moving whole rows and adjusting all same-sheet formula references is
        # a realistic alternate valid layout (title/header move together).
        assert delta > 0
        sheetdata = self.sheet.find(q('sheetData'))
        for row in sheetdata:
            row.set('r', str(int(row.get('r')) + delta))
            for cell in row:
                if cell.tag != q('c'):
                    continue
                cell.set('r', re.sub(r'(\d+)$', lambda m: str(int(m.group(1)) + delta), cell.get('r')))
                f = cell.find(q('f'))
                if f is not None and f.text:
                    f.text = re.sub(r'(?<![A-Za-z0-9_])([A-Z]{1,3})(\d+)',
                                    lambda m: m.group(1) + str(int(m.group(2)) + delta), f.text)
        merges = self.sheet.find(q('mergeCells'))
        for merge in merges:
            merge.set('ref', re.sub(r'(\d+)', lambda m: str(int(m.group(1)) + delta), merge.get('ref')))

    def save(self, path):
        self.files[SHEET_FILE] = ET.tostring(self.sheet, encoding='utf-8', xml_declaration=True)
        self.files[STYLES_FILE] = ET.tostring(self.styles, encoding='utf-8', xml_declaration=True)
        with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED, compresslevel=9) as z:
            for name, content in self.files.items():
                z.writestr(name, content)


def assert_case(title, mutate, should_pass):
    with tempfile.TemporaryDirectory() as temporary:
        path = Path(temporary) / 'submission.xlsx'
        book = Mutator()
        mutate(book)
        book.save(path)
        result = validate(path)
        assert result['passed'] is should_pass, (title, result)
    print(f"{'ACCEPTED' if should_pass else 'REJECTED'} as expected: {title}")


def main():
    base = validate(GOLD)
    assert base['passed'] and base['checked_derived_cells'] == 764 and base['checked_missing_cells'] == 181, base
    print('PASS: Gold baseline; 764 numbers, 181 genuine blanks')
    source = load_source(BASE / 'input.xlsx')
    total_1992 = sum(source['Sales'][(1992, s)] for s in PART_SECTORS if source['Sales'][(1992, s)] is not None)
    assert total_1992 - source['Sales'][(1992, 'Total')] == 22
    print('PASS: 1992 sector-summed Sales Total is 22 MWh greater than published Total')

    assert_case('safe IFERROR formula', lambda b: b.formula('R7', 'IFERROR(L7/Q7*100,0)'), True)
    assert_case('safe IF formula', lambda b: b.formula('R7', 'IF(Q7>0,L7/Q7*100,0)'), True)
    assert_case('safe SUM formula', lambda b: b.formula('R7', 'SUM(L7/Q7*100,0)'), True)
    assert_case('safe precise ROUND formula', lambda b: b.formula('R7', 'ROUND(L7/Q7*100,12)'), True)
    assert_case('rounded formula loses required precision', lambda b: b.formula('R7', 'ROUND(L7/Q7*100,2)'), False)

    share = source['Customers'][(2003, 'Transportation')]
    denom = sum(source['Customers'][(2003, s)] for s in PART_SECTORS if source['Customers'][(2003, s)] is not None)
    assert_case('tiny share with +2% error', lambda b: b.number('K20', share / denom * 1.02), False)
    assert_case('published 1992 Total in place of sector sum',
                lambda b: b.number('B9', source['Sales'][(1992, 'Residential')] / source['Sales'][(1992, 'Total')]), False)
    assert_case('wrong usage precision', lambda b: b.numformat('L7', '#,##0.000'), False)
    assert_case('wrong percent index', lambda b: b.numformat('R7', '0.00%'), False)
    assert_case('NA replaced by zero', lambda b: b.number('E20', 0), False)
    assert_case('1990 YoY filled with zero', lambda b: b.number('W7', 0), False)
    assert_case('extra distant AH column', lambda b: b.number('AH7', 123), False)
    assert_case('extra 2025 data row at A50', lambda b: b.number('A50', 2025), False)
    assert_case('missing source attribution',
                lambda b: (b.text('A45', 'Notes: sample input'), b.text('A2', 'United States Electricity Profile 2024')), False)

    assert_case('valid source name without Source prefix',
                lambda b: b.text('A45', 'U.S. Energy Information Administration (EIA), Table 8'), True)
    assert_case('valid full agency name',
                lambda b: b.text('A45', 'U.S. Energy Information Administration, Table 8'), True)
    assert_case('bare EIA is not a source attribution',
                lambda b: b.text('A45', 'EIA'), False)
    assert_case('negative disclaimer is not a source attribution',
                lambda b: b.text('A45', 'Data not provided by EIA'), False)
    assert_case('title containing EIA is not a substitute for a source note',
                lambda b: b.text('A45', 'Notes: generated data'), False)
    assert_case('source label itself negated does not count',
                lambda b: b.text('A45', 'Source: Data not provided by EIA'), False)
    assert_case('source attribution followed by NA clarification',
                lambda b: b.text('A45', 'Source: EIA Table 8. NA means not applicable, not provided by EIA; blank cells are intentional.'), True)
    assert_case('source attribution followed by sector disclaimer',
                lambda b: b.text('A45', 'Source: EIA Table 8. Data for 2003 Transportation are not from EIA.'), True)
    assert_case('source attribution followed by derived-share disclaimer',
                lambda b: b.text('A45', 'Source: EIA Table 8, no EIA-derived percentages included.'), True)
    assert_case('explicit full agency source at top with U.S. abbreviation',
                lambda b: (b.text('A45','Notes: generated data'), b.text('A3', 'Source: U.S. Energy Information Administration, Table 8')), True)
    assert_case('explicit source attribution before header',
                lambda b: (b.text('A45', 'Notes: generated data'), b.text('A3', 'Source: EIA Table 8')), True)
    assert_case('immediately pre-header full agency reference',
                lambda b: (b.text('A45', 'Notes: generated data'), b.text('A4', 'U.S. Energy Information Administration (EIA), Table 8')), True)
    assert_case('source URL in note',
                lambda b: b.text('A45', 'https://www.eia.gov/electricity/State/unitedstates/state_tables.php'), True)
    assert_case('negative YoY format with brackets',
                lambda b: b.numformat('W8', '0.00%;(0.00%)'), True)
    assert_case('two sections: @ does not format negative numbers',
                lambda b: b.numformat('W8', '0.00%;@'), False)
    assert_case('three numeric format sections, signed negative and zero',
                lambda b: b.numformat('W8', '0.00%;-0.00%;0.00%'), True)
    assert_case('three numeric format sections, bracketed negative and zero',
                lambda b: b.numformat('W8', '0.00%;(0.00%);0.00%'), True)
    assert_case('four format sections include genuine text @',
                lambda b: b.numformat('W8', '0.00%;(0.00%);0.00%;@'), True)
    assert_case('third section @ incorrectly formats zeros',
                lambda b: b.numformat('W8', '0.00%;-0.00%;@'), False)
    assert_case('wrong zero section precision',
                lambda b: b.numformat('W8', '0.00%;-0.00%;0.000%'), False)
    assert_case('wrong decimals even inside negative brackets',
                lambda b: b.numformat('W8', '0.00%;(0.000%)'), False)
    assert_case('number 2024 in decorative pre-table title',
                lambda b: b.number('A1', 2024), True)
    assert_case('extraneous Year label in note not second header',
                lambda b: (b.text('A50', 'Year'), b.text('B51', 'Residential')), True)
    assert_case('genuine table header moved to row 30',
                lambda b: b.shift_rows(25), True)
    # Reproduction is byte-identical across rebuilds, and the ZIP creator
    # platform field is fixed independently of the host OS.
    with tempfile.TemporaryDirectory() as temporary:
        first, second = Path(temporary) / 'first.xlsx', Path(temporary) / 'second.xlsx'
        sheet, styles = make_workbook(source)
        make_package(sheet, styles, first)
        make_package(sheet, styles, second)
        digest = lambda x: hashlib.sha256(x.read_bytes()).hexdigest()
        assert digest(first) == digest(second) == digest(GOLD), 'Gold rebuild is not byte-identical'
        with zipfile.ZipFile(first) as z:
            assert all(info.create_system == 3 for info in z.infolist())
        print('PASS: rebuilt Gold SHA-256 matches shipped Gold and ZIP platform fields are fixed')
    print('ALL STDLIB REGRESSION TESTS PASSED')


if __name__ == '__main__':
    main()
