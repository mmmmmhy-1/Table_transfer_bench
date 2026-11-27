#!/usr/bin/env python3
"""Rebuild the Case2 Gold workbook with Python's standard library only.

No artifact_tool, openpyxl, LibreOffice, stored Gold template or internet needed.
The input is parsed by the independent evaluator and the result is emitted as
standards-compliant OOXML, including formula results cached at full precision.

Usage: python build_gold.py [destination.xlsx]
"""
from __future__ import annotations

from collections import defaultdict
from pathlib import Path
import re
import sys
import zipfile
import xml.etree.ElementTree as ET

from evaluate import BASE, PART_SECTORS, SECTORS, col_letters, load_source

NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
REL_DOC = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
REL_PKG = 'http://schemas.openxmlformats.org/package/2006/relationships'
CT = 'http://schemas.openxmlformats.org/package/2006/content-types'
ET.register_namespace('', NS)


def xml_bytes(root):
    return ET.tostring(root, encoding='utf-8', xml_declaration=True)


def el(parent, tag, attrib=None, text=None, namespace=NS):
    item = ET.SubElement(parent, f'{{{namespace}}}{tag}', attrib or {})
    if text is not None:
        item.text = str(text)
    return item


def make_styles():
    root = ET.Element(f'{{{NS}}}styleSheet')
    fmts = el(root, 'numFmts', {'count': '4'})
    codes = ['0.00%', '0.00000%', '#,##0.00', '#,##0.0']
    for i, code in enumerate(codes, 164):
        el(fmts, 'numFmt', {'numFmtId': str(i), 'formatCode': code})

    fonts = el(root, 'fonts', {'count': '5'})
    for spec in [
        {'size': 11, 'color': '192A42'},
        {'size': 16, 'color': 'FFFFFF', 'bold': True},
        {'size': 10, 'color': 'FFFFFF'},
        {'size': 10, 'color': 'FFFFFF', 'bold': True},
        {'size': 10, 'color': '64748B'},
    ]:
        f = el(fonts, 'font')
        el(f, 'sz', {'val': str(spec['size'])})
        el(f, 'color', {'rgb': 'FF' + spec['color']})
        el(f, 'name', {'val': 'Aptos'})
        if spec.get('bold'):
            el(f, 'b')

    fills = el(root, 'fills', {'count': '8'})
    el(el(fills, 'fill'), 'patternFill', {'patternType': 'none'})
    el(el(fills, 'fill'), 'patternFill', {'patternType': 'gray125'})
    for color in ['0D2B4F', '214D75', 'EBF1F7', '17466F', '3F7197', 'F2F6FA']:
        fill = el(fills, 'fill')
        pattern = el(fill, 'patternFill', {'patternType': 'solid'})
        el(pattern, 'fgColor', {'rgb': 'FF' + color})
        el(pattern, 'bgColor', {'indexed': '64'})

    borders = el(root, 'borders', {'count': '1'})
    border = el(borders, 'border')
    for side in ('left', 'right', 'top', 'bottom', 'diagonal'):
        el(border, side)
    style_base = el(root, 'cellStyleXfs', {'count': '1'})
    el(style_base, 'xf', {'numFmtId': '0', 'fontId': '0', 'fillId': '0', 'borderId': '0'})
    xfs = el(root, 'cellXfs', {'count': '0'})
    styles = {}

    def style(font=0, fill=0, fmt=0, halign=None, valign='center', wrap=False):
        key = (font, fill, fmt, halign, valign, wrap)
        if key not in styles:
            attrs = {'fontId': str(font), 'fillId': str(fill), 'borderId': '0',
                     'numFmtId': str(fmt), 'xfId': '0', 'applyAlignment': '1',
                     'applyNumberFormat': '1' if fmt else '0', 'applyFill': '1'}
            xf = el(xfs, 'xf', attrs)
            align = {'vertical': valign, 'wrapText': '1' if wrap else '0'}
            if halign:
                align['horizontal'] = halign
            el(xf, 'alignment', align)
            styles[key] = len(styles)
        return styles[key]

    index = {
        'title': style(1, 2, halign='left'),
        'subtitle': style(2, 3),
        'editorial': style(4, 4, wrap=True),
        'parent': style(3, 5, halign='center'),
        'child': style(3, 6, halign='center'),
        'year': style(0, 0, halign='center'),
        'year_alt': style(0, 7, halign='center'),
        'notes': style(4, 0),
    }
    for i, metric in enumerate(['sales', 'customers', 'usage', 'index', 'yoy']):
        fmt = {0: 164, 1: 165, 2: 166, 3: 167, 4: 164}[i]
        index[metric] = style(0, 0, fmt, 'right')
        index[metric + '_alt'] = style(0, 7, fmt, 'right')
    xfs.set('count', str(len(styles)))
    styles_parent = el(root, 'cellStyles', {'count': '1'})
    el(styles_parent, 'cellStyle', {'name': 'Normal', 'xfId': '0', 'builtinId': '0'})
    el(root, 'dxfs', {'count': '0'})
    el(root, 'tableStyles', {'count': '0', 'defaultTableStyle': 'TableStyleMedium2', 'defaultPivotStyle': 'PivotStyleLight16'})
    return xml_bytes(root), index


def make_workbook(data):
    styles, style = make_styles()
    root = ET.Element(f'{{{NS}}}worksheet')
    views = el(root, 'sheetViews')
    el(views, 'sheetView', {'workbookViewId': '0', 'showGridLines': '0'})
    el(root, 'sheetFormatPr', {'defaultRowHeight': '20', 'defaultColWidth': '18'})
    cols = el(root, 'cols')
    el(cols, 'col', {'min': '1', 'max': '1', 'width': '12', 'customWidth': '1'})
    el(cols, 'col', {'min': '2', 'max': '28', 'width': '19', 'customWidth': '1'})
    rows = el(root, 'sheetData')
    byrow = defaultdict(list)

    def cell(ref, value=None, formula=None, style_id=0):
        assert (formula is None or isinstance(value, (float, int)))
        match = re.fullmatch(r'([A-Z]+)([1-9][0-9]*)', ref)
        assert match, ref
        row = int(match.group(2))
        attrs = {'r': ref, 's': str(style_id)}
        c = ET.Element(f'{{{NS}}}c', attrs)
        if formula is not None:
            el(c, 'f', text=formula.lstrip('='))
        if isinstance(value, str):
            c.set('t', 'inlineStr')
            el(el(c, 'is'), 't', text=value)
        elif value is not None:
            el(c, 'v', text=format(value, '.17g') if isinstance(value, float) else str(value))
        byrow[row].append((match.group(1), c))

    for ref, value, st in [
        ('A1', 'U.S. Electricity Consumption Profile | 1990–2024', 'title'),
        ('A2', 'EIA United States Electricity Profile 2024 · Table 8 · Retail electricity sales and customer accounts', 'subtitle'),
        ('A3', 'National totals are sums of applicable sectors (not published Total); usage = MWh/account; index uses recomputed totals; YoY = current usage / prior-year usage - 1.', 'editorial'),
        ('A5', 'Year', 'parent'),
        ('B5', 'Sales Share (%)', 'parent'),
        ('G5', 'Customer Share (%)', 'parent'),
        ('L5', 'Usage per Customer (MWh/customer)', 'parent'),
        ('R5', 'Usage Index (US=100)', 'parent'),
        ('W5', 'YoY Usage Growth (%)', 'parent'),
        ('A43', 'Total Sales and Customers are independently recomputed each year by summing applicable sectors; published source Total is not used.', 'notes'),
        ('A44', 'Other valid through 2002; Transportation begins in 2003. YoY is blank without a valid prior year. All results retain full precision.', 'notes'),
        ('A45', 'Source: https://www.eia.gov/electricity/State/unitedstates/state_tables.php', 'notes'),
    ]:
        cell(ref, value, style_id=style[st])

    children = list(PART_SECTORS) * 2 + list(SECTORS) + list(PART_SECTORS) + list(SECTORS)
    for j, sector in enumerate(children, 2):
        cell(f'{col_letters(j)}6', sector, style_id=style['child'])

    totals = {}
    usage = {}
    for year in range(1990, 2025):
        sales = sum(data['Sales'][(year, s)] for s in PART_SECTORS if data['Sales'][(year, s)] is not None)
        customers = sum(data['Customers'][(year, s)] for s in PART_SECTORS if data['Customers'][(year, s)] is not None)
        if sales <= 0 or customers <= 0:
            raise ValueError(f'Invalid source totals at {year}')
        totals[year] = {'Sales': sales, 'Customers': customers}
        usage[year] = {}
        for sector in PART_SECTORS:
            s, c = data['Sales'][(year, sector)], data['Customers'][(year, sector)]
            if (s is None) != (c is None):
                raise ValueError(f'Incompatible applicability at {year}/{sector}')
            if c is not None and c <= 0:
                raise ValueError(f'Nonpositive customers at {year}/{sector}')
            usage[year][sector] = s / c if s is not None else None
        usage[year]['Total'] = sales / customers

    numeric = 0
    empty = 0
    for year in range(1990, 2025):
        r = year - 1990 + 7
        stripe = '_alt' if (r - 7) % 2 else ''
        cell(f'A{r}', year, style_id=style['year' + stripe])
        for kind, start, sectors in [
            ('sales', 2, PART_SECTORS),
            ('customers', 7, PART_SECTORS),
            ('usage', 12, SECTORS),
            ('index', 18, PART_SECTORS),
            ('yoy', 23, SECTORS),
        ]:
            for offset, sector in enumerate(sectors):
                ref = f'{col_letters(start + offset)}{r}'
                formula = None
                result = None
                if kind == 'sales':
                    amount = data['Sales'][(year, sector)]
                    if amount is not None:
                        result = amount / totals[year]['Sales']
                        formula = f'{amount}/{totals[year]["Sales"]}'
                elif kind == 'customers':
                    amount = data['Customers'][(year, sector)]
                    if amount is not None:
                        result = amount / totals[year]['Customers']
                        formula = f'{amount}/{totals[year]["Customers"]}'
                elif kind == 'usage':
                    result = usage[year][sector]
                    if result is not None:
                        if sector == 'Total':
                            sales_expr = '+'.join(str(data['Sales'][(year, s)]) for s in PART_SECTORS if data['Sales'][(year, s)] is not None)
                            customer_expr = '+'.join(str(data['Customers'][(year, s)]) for s in PART_SECTORS if data['Customers'][(year, s)] is not None)
                            formula = f'({sales_expr})/({customer_expr})'
                        else:
                            formula = f'{data["Sales"][(year, sector)]}/{data["Customers"][(year, sector)]}'
                elif kind == 'index':
                    u = usage[year][sector]
                    if u is not None:
                        result = u / usage[year]['Total'] * 100
                        formula = f'{col_letters(12+offset)}{r}/Q{r}*100'
                elif kind == 'yoy':
                    u = usage[year][sector]
                    prev = usage[year-1][sector] if year > 1990 else None
                    if u is not None and prev is not None and prev != 0:
                        result = u / prev - 1
                        formula = f'{col_letters(12+offset)}{r}/{col_letters(12+offset)}{r-1}-1'
                if result is None:
                    empty += 1
                else:
                    numeric += 1
                cell(ref, result, formula, style_id=style[kind + stripe])
    assert (numeric, empty) == (764, 181), (numeric, empty)

    for r in range(1, 46):
        if r in (1, 2, 3, 5, 6):
            height = {1: 34, 2: 23, 3: 26, 5: 28, 6: 27}[r]
        elif r in (43, 44, 45):
            height = 20
        else:
            height = 20
        row = el(rows, 'row', {'r': str(r), 'ht': str(height), 'customHeight': '1'})
        for _, c in sorted(byrow[r], key=lambda t: len(t[0])*100 + sum((ord(x)-64) * 26**i for i, x in enumerate(t[0][::-1]))):
            row.append(c)

    merges = el(root, 'mergeCells', {'count': '12'})
    for rng in ['A1:AB1', 'A2:AB2', 'A3:AB3', 'A5:A6',
                'B5:F5', 'G5:K5', 'L5:Q5', 'R5:V5', 'W5:AB5',
                'A43:AB43', 'A44:AB44', 'A45:AB45']:
        el(merges, 'mergeCell', {'ref': rng})
    el(root, 'pageMargins', {'left': '0.25', 'right': '0.25', 'top': '0.4',
                             'bottom': '0.4', 'header': '0.2', 'footer': '0.2'})
    return xml_bytes(root), styles


def make_package(sheet_bytes, styles_bytes, destination):
    content = f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="{CT}">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
</Types>'''.encode()
    root_rels = f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="{REL_PKG}"><Relationship Id="rId1" Type="{REL_DOC}/officeDocument" Target="xl/workbook.xml"/></Relationships>'''.encode()
    book = f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="{NS}" xmlns:r="{REL_DOC}"><bookViews><workbookView/></bookViews><sheets><sheet name="Consumption Profile" sheetId="1" r:id="rId1"/></sheets><calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>'''.encode()
    book_rels = f'''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="{REL_PKG}"><Relationship Id="rId1" Type="{REL_DOC}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="{REL_DOC}/styles" Target="styles.xml"/></Relationships>'''.encode()
    with zipfile.ZipFile(destination, 'w', zipfile.ZIP_DEFLATED, compresslevel=9) as z:
        for name, blob in [('[Content_Types].xml', content), ('_rels/.rels', root_rels),
                           ('xl/workbook.xml', book), ('xl/_rels/workbook.xml.rels', book_rels),
                           ('xl/worksheets/sheet1.xml', sheet_bytes), ('xl/styles.xml', styles_bytes)]:
            # ZIP entries get fixed timestamps, so the same source produces
            # byte-identical workbooks on repeated clean-room rebuilds.
            info = zipfile.ZipInfo(name, date_time=(1980, 1, 1, 0, 0, 0))
            info.compress_type = zipfile.ZIP_DEFLATED
            # Python picks Unix(3) or Windows(0) by the host platform unless
            # both the creator system and mode bits are fixed explicitly.
            info.create_system = 3
            info.external_attr = 0o600 << 16
            z.writestr(info, blob, compress_type=zipfile.ZIP_DEFLATED, compresslevel=9)


def main():
    out = Path(sys.argv[1]).resolve() if len(sys.argv) > 1 else BASE / 'gold_output.xlsx'
    data = load_source(BASE / 'input.xlsx')
    sheet, styles = make_workbook(data)
    make_package(sheet, styles, out)
    print(f'Gold rebuilt using stdlib only: {out} ({out.stat().st_size:,} bytes)')


if __name__ == '__main__':
    main()
