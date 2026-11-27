#!/usr/bin/env python3
"""Rebuild the reference Gold from this case's distributed input.xlsx only.

Only stdlib ZIP/XML is used for *reading* XLSX data; artifact_tool performs all
workbook creation, formula and formatting edits. Original EIA published prices
are NOT used by this builder.
"""
from __future__ import annotations

import re
import sys
import zipfile
import xml.etree.ElementTree as ET
from pathlib import Path
from artifact_tool import Workbook, SpreadsheetFile

BASE = Path(__file__).resolve().parent
SECTORS = ('Residential', 'Commercial', 'Industrial', 'Other', 'Transportation', 'Total')
PREMIUM_SECTORS = SECTORS[:-1]
XNS = {'x': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}


def col_letters(n: int) -> str:
    ans = ''
    while n:
        n, rem = divmod(n - 1, 26)
        ans = chr(65 + rem) + ans
    return ans


def parse_xlsx_cells(path: Path):
    with zipfile.ZipFile(path) as z:
        ss = []
        if 'xl/sharedStrings.xml' in z.namelist():
            root = ET.fromstring(z.read('xl/sharedStrings.xml'))
            ss = [''.join(t.itertext()) for t in root.findall('x:si', XNS)]
        sheet = ET.fromstring(z.read('xl/worksheets/sheet1.xml'))
        entries = {}
        for row in sheet.findall('.//x:sheetData/x:row', XNS):
            for c in row.findall('x:c', XNS):
                raw = c.find('x:v', XNS)
                inline = c.find('x:is', XNS)
                if raw is None and inline is None:
                    continue
                value = raw.text if raw is not None else ''.join(inline.itertext())
                if value is None:
                    continue
                kind = c.get('t')
                if kind == 's':
                    value = ss[int(value)]
                elif kind not in ('str', 'inlineStr', 'e'):
                    try:
                        value = float(value)
                        if value.is_integer():
                            value = int(value)
                    except (TypeError, ValueError):
                        pass
                entries[c.get('r')] = value
        return entries


def load_input(path: Path):
    cells = parse_xlsx_cells(path)
    m = re.match(r'^Table 8\.', str(cells.get('A1', '')).strip())
    if not m:
        raise ValueError('Source is not EIA Table 8')
    header = next((r for r in range(1, 15) if str(cells.get(f'A{r}', '')).strip() == 'Sector'), None)
    if header is None:
        raise ValueError('Could not identify source Year/Sector header')
    years = {}
    for j in range(2, 60):
        raw = cells.get(f'{col_letters(j)}{header}', '')
        match = re.search(r'Year\s*(\d{4})', str(raw), re.I)
        if match:
            years[int(match.group(1))] = col_letters(j)
    if sorted(years) != list(range(1990, 2025)):
        raise ValueError('Incomplete or duplicated source year headers')
    starts = {}
    for r in range(header + 1, 65):
        label = str(cells.get(f'A{r}', '')).strip().lower()
        if label.startswith('sales (megawatt'):
            starts['Sales'] = r
        elif label.startswith('revenue (thousand'):
            starts['Revenue'] = r
        elif label == 'customers':
            starts['Customers'] = r
    if set(starts) != {'Sales', 'Revenue', 'Customers'}:
        raise ValueError('Source Sales, Revenue and Customers blocks not found')
    data = {metric: {} for metric in starts}
    for metric, block in starts.items():
        for offset, sector in enumerate(SECTORS, start=1):
            row = block + offset
            if str(cells.get(f'A{row}', '')).strip() != sector:
                raise ValueError(f'{metric} source sector mismatch at row {row}')
            for year, letter in years.items():
                raw = cells.get(f'{letter}{row}')
                if raw == 'NA':
                    val = None
                elif isinstance(raw, (float, int)) and raw >= 0:
                    val = raw
                else:
                    raise ValueError(f'Unexpected source value at {letter}{row}: {raw!r}')
                data[metric][(year, sector)] = val
    for k in data['Sales']:
        if (data['Sales'][k] is None) != (data['Revenue'][k] is None):
            raise ValueError(f'Inconsistent Sales / Revenue coverage: {k}')
        if data['Sales'][k] == 0:
            raise ValueError(f'Zero-sales row needs an explicit price policy: {k}')
    return data


def main():
    src = BASE / 'input.xlsx'
    out = Path(sys.argv[1]).resolve() if len(sys.argv) > 1 else BASE / 'gold_output.xlsx'
    # Input metric/year alignment is necessary parsing for new price facts;
    # it is not an independent OP1 output because source measurements are
    # not separately re-expressed in the final business report.
    data = load_input(src)
    wb = Workbook.create()
    sh = wb.worksheets.add('Price Dynamics')
    sh.get_range('A1:R1').merge()
    sh.get_range('A1').values = [['U.S. Electricity Retail Price Dynamics | 1990–2024']]
    sh.get_range('A2:R2').merge()
    sh.get_range('A2').values = [['EIA United States Electricity Profile 2024 · Source: Table 8 · Annual retail electricity prices']]
    sh.get_range('A3:R3').merge()
    sh.get_range('A3').values = [['Price = Revenue (thousand USD) / Sales (MWh) × 100; YoY = Price(t) / Price(t−1) − 1; Premium = Sector Price / U.S. Total Price − 1']]
    sh.get_range('A5:A6').merge()
    sh.get_range('A5').values = [['Year']]
    headers = [('B5:G5', 'Average Price (cents/kWh)'), ('H5:M5', 'YoY Change (%)'), ('N5:R5', 'Premium vs US (%)')]
    for rg, label in headers:
        sh.get_range(rg).merge()
        sh.get_range(rg.split(':')[0]).values = [[label]]
    sh.get_range('B6:R6').values = [list(SECTORS) + list(SECTORS) + list(PREMIUM_SECTORS)]
    sh.get_range('A7:A41').values = [[year] for year in range(1990, 2025)]

    # Block writes, keeping undefined Year/Sector cells genuinely blank.
    # The Price formula embeds its two source measurements since the submission
    # is required to contain only ONE analytical worksheet.
    ranges = {
        'Price': {sector: 2 + i for i, sector in enumerate(SECTORS)},
        'YoY': {sector: 8 + i for i, sector in enumerate(SECTORS)},
        'Premium': {sector: 14 + i for i, sector in enumerate(PREMIUM_SECTORS)},
    }
    for sector in SECTORS:
        for task in ('Price', 'YoY', 'Premium'):
            if task == 'Premium' and sector == 'Total':
                continue
            idx = ranges[task][sector]
            letter = col_letters(idx)
            batch = []
            # Sparse cells are skipped rather than written as a fake zero.
            for year in range(1990, 2025):
                r = 7 + year - 1990
                sales = data['Sales'][(year, sector)]
                revenue = data['Revenue'][(year, sector)]
                if task == 'Price':
                    formula = f'={repr(revenue)}/{repr(sales)}*100' if sales is not None else None
                elif task == 'YoY':
                    prev = data['Sales'].get((year - 1, sector))
                    formula = f'={col_letters(ranges["Price"][sector])}{r}/{col_letters(ranges["Price"][sector])}{r-1}-1' if sales is not None and prev is not None else None
                else:
                    formula = f'={col_letters(ranges["Price"][sector])}{r}/G{r}-1' if sales is not None else None
                if formula is not None:
                    batch.append((r, formula))
            # The coverage for each industry is contiguous across the
            # 2003 classification break, so each batch is a single range.
            if batch:
                rr = f'{letter}{batch[0][0]}:{letter}{batch[-1][0]}'
                if batch[-1][0] - batch[0][0] + 1 != len(batch):
                    raise ValueError(f'Source coverage unexpectedly fragmented: {sector}, {task}')
                sh.get_range(rr).formulas = [[f] for _, f in batch]

    # Presentation is editorial; task correctness is in numeric semantics.
    sh.get_range('A1:R1').format = {'fill': '#0D2B4F', 'font': {'bold': True, 'size': 16, 'color': '#FFFFFF'}, 'row_height': 34, 'vertical_alignment': 'center'}
    sh.get_range('A2:R2').format = {'fill': '#214D75', 'font': {'size': 10, 'color': '#FFFFFF'}, 'row_height': 23}
    sh.get_range('A3:R3').format = {'fill': '#EBF1F7', 'font': {'size': 9, 'color': '#35506B'}, 'row_height': 25}
    sh.get_range('A5:R5').format = {'fill': '#17466F', 'font': {'bold': True, 'color': '#FFFFFF'}, 'row_height': 28, 'horizontal_alignment': 'center', 'vertical_alignment': 'center'}
    sh.get_range('A6:R6').format = {'fill': '#3F7197', 'font': {'bold': True, 'color': '#FFFFFF'}, 'row_height': 27, 'horizontal_alignment': 'center', 'vertical_alignment': 'center'}
    for row in range(7, 42):
        if (row - 7) % 2 == 1:
            sh.get_range(f'A{row}:R{row}').format.fill = '#F2F6FA'
        if row == 20:  # 2003 classification boundary
            sh.get_range(f'A{row}:R{row}').format.fill = '#FFF1D9'
    sh.get_range('A7:A41').format = {'font': {'bold': True, 'color': '#163E63'}, 'horizontal_alignment': 'center', 'row_height': 20}
    sh.get_range('B7:G41').set_number_format('0.00')
    sh.get_range('H7:R41').set_number_format('0.00%')
    sh.get_range('B7:R41').format.horizontal_alignment = 'right'
    sh.get_range('A1:A45').format.column_width = 10
    sh.get_range('B1:R45').format.column_width = 18
    sh.get_range('D1:D45').format.column_width = 15
    sh.get_range('E1:E45').format.column_width = 17
    sh.get_range('F1:F45').format.column_width = 20
    sh.get_range('K1:K45').format.column_width = 18
    sh.get_range('L1:L45').format.column_width = 20
    sh.get_range('Q1:Q45').format.column_width = 20
    sh.get_range('A43:R43').merge()
    sh.get_range('A43').values = [['An empty cell means the source category is not applicable or the preceding comparable year is unavailable. Empty is NOT zero.']]
    sh.get_range('A44:R44').merge()
    sh.get_range('A44').values = [['Other applies through 2002; Transportation begins in 2003. The 2003 Transportation YoY is intentionally blank.']]
    sh.get_range('A45:R45').merge()
    sh.get_range('A45').values = [['Source: https://www.eia.gov/electricity/State/unitedstates/state_tables.php']]
    sh.get_range('A43:R45').format = {'font': {'size': 10, 'color': '#64748B'}, 'row_height': 20}
    SpreadsheetFile.export_xlsx(wb).save(str(out))
    print(f'Gold created: {out} | 35 years × 17 derived columns + Year | {out.stat().st_size:,} B')


if __name__ == '__main__':
    main()
